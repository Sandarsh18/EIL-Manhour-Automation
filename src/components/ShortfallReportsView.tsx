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
} from 'lucide-react';
import {
  SavedProject,
  RollupPeriodMode,
  QuarterNumber,
  RollupJobRow,
} from '../types/eil.ts';
import {
  computeShortfallRollup,
  getAvailableRollupYears,
  QUARTER_META,
} from '../../server/shortfallRollup.ts';

interface ShortfallReportsViewProps {
  projects: SavedProject[];
  defaultYear: number;
  defaultQuarter: QuarterNumber;
  onOpenProject: (projectId: string) => Promise<void>;
  onExportExcel: (params: {
    mode: RollupPeriodMode;
    year: number;
    quarter: QuarterNumber;
    monthProjectOverrides: Record<string, string | null>;
  }) => Promise<string | null>;
  onBackToWorkflow: () => void;
  isExporting?: boolean;
}

type JobFilterMode = 'ALL' | 'ASSIGNED' | 'DEFICIT' | 'UNASSIGNED';
type JobSortField = 'jobNumber' | 'totalMh' | 'shortfall';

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
  defaultYear,
  defaultQuarter,
  onOpenProject,
  onExportExcel,
  onBackToWorkflow,
  isExporting = false,
}) => {
  const availableYears = useMemo(
    () => getAvailableRollupYears(projects, defaultYear),
    [projects, defaultYear]
  );

  const [mode, setMode] = useState<RollupPeriodMode>('QUARTERLY');
  const [year, setYear] = useState<number>(availableYears[0] || defaultYear);
  const [quarter, setQuarter] = useState<QuarterNumber>(defaultQuarter);
  const [monthOverrides, setMonthOverrides] = useState<Record<string, string | null>>({});

  // Job table filters & sorting
  const [jobSearch, setJobSearch] = useState('');
  const [jobFilter, setJobFilter] = useState<JobFilterMode>('ALL');
  const [sortField, setSortField] = useState<JobSortField>('jobNumber');
  const [sortAsc, setSortAsc] = useState<boolean>(true);
  const [openingId, setOpeningId] = useState<string | null>(null);
  const [lastExportedFile, setLastExportedFile] = useState<string | null>(null);

  // Keep selected year valid if availableYears changes (e.g. after first save)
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
        projects,
        monthProjectOverrides: monthOverrides,
      }),
    [mode, year, quarter, projects, monthOverrides]
  );

  const activeOverrideCount = useMemo(() => {
    const slotKeys = new Set(rollup.monthSlots.map((s) => s.monthKey));
    return Object.keys(monthOverrides).filter((k) => slotKeys.has(k)).length;
  }, [rollup.monthSlots, monthOverrides]);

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
    for (const r of rollup.jobRows) {
      if (r.periodShortfall === null) {
        unassigned++;
      } else {
        assigned++;
        if (r.periodShortfall < 0) deficit++;
      }
    }
    return { all: rollup.jobRows.length, assigned, deficit, unassigned };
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

    const sorted = [...list].sort((a: RollupJobRow, b: RollupJobRow) => {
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

    return sorted;
  }, [rollup.jobRows, jobSearch, jobFilter, sortField, sortAsc]);

  const handleExport = async () => {
    const fileName = await onExportExcel({
      mode,
      year,
      quarter,
      monthProjectOverrides: monthOverrides,
    });
    if (fileName) setLastExportedFile(fileName);
  };

  const handleOpenSaved = async (id: string) => {
    setOpeningId(id);
    try {
      await onOpenProject(id);
    } finally {
      setOpeningId(null);
    }
  };

  const renderShortfallValue = (val: number | null, compact = false) => {
    if (val === null) {
      return <span className="font-mono text-xs text-slate-400 tabular-nums">—</span>;
    }
    const base = compact
      ? 'inline-flex items-center justify-end min-w-[40px] px-1.5 py-0.5 rounded font-mono font-semibold text-xs tabular-nums'
      : 'inline-flex items-center justify-end min-w-[48px] px-2 py-0.5 rounded-md font-mono font-bold text-xs tabular-nums';

    if (val < 0) {
      return (
        <span className={`${base} bg-rose-100 border border-rose-300 text-rose-900`}>
          {fmt(val)}
        </span>
      );
    }
    if (val === 0) {
      return (
        <span className={`${base} bg-emerald-100 border border-emerald-300 text-emerald-900`}>
          0
        </span>
      );
    }
    return (
      <span className={`${base} bg-amber-200/80 border border-amber-400 text-slate-950`}>
        +{fmt(val)}
      </span>
    );
  };

  const stickyThClass =
    'sticky top-0 z-20 bg-slate-50 border-b border-slate-200 shadow-[0_1px_0_0_#e2e8f0] text-xs font-medium text-slate-600 whitespace-nowrap';
  const stickyTfootTdClass =
    'sticky bottom-0 z-20 bg-slate-50 border-t border-slate-200 shadow-[0_-1px_0_0_#e2e8f0]';

  const canExport = rollup.grandTotals.monthsIncluded > 0 && !isExporting;

  return (
    <div className="max-w-7xl mx-auto space-y-6">
      {/* Header Row */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div className="min-w-0">
          <h1 className="text-2xl font-bold text-slate-950 tracking-tight">
            {mode === 'QUARTERLY' ? 'Quarterly Shortfall' : 'Yearly Shortfall'}
          </h1>
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-1 tabular-nums">
            <span>Calendar Year (Jan–Dec)</span>
            <span aria-hidden="true">·</span>
            <span className="font-medium text-slate-800">{rollup.periodLabel}</span>
            <span aria-hidden="true">·</span>
            <span>
              {rollup.grandTotals.monthsIncluded} of {rollup.grandTotals.totalMonthsInPeriod} months included
            </span>
            {lastExportedFile && (
              <>
                <span aria-hidden="true">·</span>
                <span className="text-emerald-700 font-medium">Downloaded {lastExportedFile}</span>
              </>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onBackToWorkflow}
            className="h-10 px-3.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
          >
            <ArrowLeft className="w-3.5 h-3.5 text-slate-500" />
            <span>Back to Monthly Workflow</span>
          </button>

          <button
            type="button"
            id="download-shortfall-report-btn"
            disabled={!canExport}
            onClick={handleExport}
            className={`h-10 px-5 text-sm font-medium rounded-lg flex items-center justify-center gap-2 transition-colors whitespace-nowrap shrink-0 ${
              canExport
                ? 'bg-blue-700 hover:bg-blue-800 text-white cursor-pointer'
                : 'bg-slate-200 text-slate-400 cursor-not-allowed'
            }`}
          >
            {isExporting ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" />
                <span>Generating Excel...</span>
              </>
            ) : (
              <>
                <Download className="w-4 h-4" />
                <span>Download Excel Report</span>
              </>
            )}
          </button>
        </div>
      </div>

      {/* Period Selector Toolbar */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-3">
          {/* Quarterly / Yearly Switch */}
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg" role="tablist" aria-label="Shortfall report period mode">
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
              Quarterly (3 Months)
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
              Yearly (Jan–Dec)
            </button>
          </div>

          {/* Calendar Year Dropdown */}
          <div className="flex items-center gap-2">
            <label htmlFor="shortfall-year-select" className="text-xs font-medium text-slate-600 whitespace-nowrap">
              Year
            </label>
            <select
              id="shortfall-year-select"
              value={year}
              onChange={(e) => setYear(Number(e.target.value))}
              className="h-9 px-3 text-xs font-mono font-semibold text-slate-900 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-blue-600 cursor-pointer tabular-nums"
            >
              {availableYears.map((yr) => (
                <option key={yr} value={yr}>
                  {yr}
                </option>
              ))}
            </select>
          </div>

          {/* Quarter Selector (Quarterly Mode) */}
          {mode === 'QUARTERLY' && (
            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
              {([1, 2, 3, 4] as QuarterNumber[]).map((q) => (
                <button
                  key={q}
                  type="button"
                  onClick={() => setQuarter(q)}
                  className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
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

        <div className="flex items-center gap-3 text-xs text-slate-500">
          {activeOverrideCount > 0 && (
            <button
              type="button"
              onClick={resetPeriodOverrides}
              className="h-8 px-2.5 text-xs font-medium text-blue-700 hover:bg-blue-50 rounded-lg flex items-center gap-1.5 transition-colors cursor-pointer whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Reset to Auto-Latest</span>
            </button>
          )}
          <span className="whitespace-nowrap">Formula: Shortfall = Assigned WH − Total</span>
        </div>
      </div>

      {/* Empty State if zero saved projects exist overall */}
      {projects.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-xl py-16 px-6 text-center space-y-3">
          <FolderOpen className="w-8 h-8 text-slate-400 mx-auto" />
          <h2 className="text-base font-semibold text-slate-900">No Saved Monthly Projects Yet</h2>
          <p className="text-sm text-slate-600 max-w-md mx-auto">
            Complete a monthly calculation in Steps 1–3, enter your Assigned WH, and click Save Project. Saved months automatically roll up here into Quarterly and Yearly Shortfall reports.
          </p>
          <div className="pt-2">
            <button
              type="button"
              onClick={onBackToWorkflow}
              className="h-10 px-5 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer"
            >
              Go to Monthly Workflow
            </button>
          </div>
        </div>
      ) : (
        <>
          {/* Single-Elevation Summary Ledger Strip */}
          <div className="bg-white border border-slate-200 rounded-xl grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
            <div className="px-5 py-4">
              <div className="text-xs text-slate-500">Period Total Manhours</div>
              <div className="text-2xl font-mono font-semibold text-blue-700 mt-1 tabular-nums">
                {fmt(rollup.grandTotals.totalManhours)}{' '}
                <span className="text-xs font-normal text-slate-400">MH</span>
              </div>
              <div className="text-xs text-slate-500 mt-1 tabular-nums">
                Exp {fmt(rollup.grandTotals.expediting)} · Insp {fmt(rollup.grandTotals.inspection)} · Oth{' '}
                {fmt(rollup.grandTotals.others)}
              </div>
            </div>

            <div className="px-5 py-4">
              <div className="text-xs text-slate-500">Period Assigned WH</div>
              <div className="text-2xl font-mono font-semibold text-slate-950 mt-1 tabular-nums">
                {rollup.grandTotals.assignedWh !== null ? (
                  <>
                    {fmt(rollup.grandTotals.assignedWh)}{' '}
                    <span className="text-xs font-normal text-slate-400">WH</span>
                  </>
                ) : (
                  <span className="text-slate-400">—</span>
                )}
              </div>
              <div className="text-xs text-slate-500 mt-1">
                {rollup.grandTotals.assignedWh !== null
                  ? 'Sum of assigned working hours'
                  : 'No Assigned WH entered yet'}
              </div>
            </div>

            <div className="px-5 py-4">
              <div className="text-xs text-slate-500">
                {mode === 'QUARTERLY' ? `Q${quarter} Net Shortfall` : `${year} Yearly Shortfall`}
              </div>
              <div
                className={`text-2xl font-mono font-semibold mt-1 tabular-nums ${
                  rollup.grandTotals.shortfall === null
                    ? 'text-slate-400'
                    : rollup.grandTotals.shortfall < 0
                    ? 'text-rose-700'
                    : rollup.grandTotals.shortfall === 0
                    ? 'text-emerald-700'
                    : 'text-amber-800'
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
              <div className="text-xs text-slate-500 mt-1">
                {rollup.grandTotals.shortfall === null
                  ? 'Assign WH in monthly reviews'
                  : rollup.grandTotals.shortfall < 0
                  ? 'Deficit (Total exceeded Assigned WH)'
                  : rollup.grandTotals.shortfall === 0
                  ? 'Balanced (Assigned WH = Total)'
                  : 'Surplus (Assigned WH above Total)'}
              </div>
            </div>

            <div className="px-5 py-4">
              <div className="text-xs text-slate-500">Period Coverage</div>
              <div className="text-2xl font-mono font-semibold text-slate-950 mt-1 tabular-nums">
                {rollup.grandTotals.monthsIncluded}
                <span className="text-sm font-normal text-slate-400">
                  /{rollup.grandTotals.totalMonthsInPeriod} months
                </span>
              </div>
              <div className="text-xs text-slate-500 mt-1 tabular-nums">
                {rollup.grandTotals.uniqueJobCount} unique job
                {rollup.grandTotals.uniqueJobCount === 1 ? '' : 's'} · {jobCounts.deficit} in deficit
              </div>
            </div>
          </div>

          {/* Month Selection & Manual Picker Strip */}
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
              <div>
                <h2 className="text-sm font-semibold text-slate-950">Included Monthly Projects</h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Automatically selects the latest saved project for each month. Use any month selector to switch saves or exclude a month.
                </p>
              </div>
              <span className="text-xs text-slate-500 tabular-nums">
                {rollup.grandTotals.monthsIncluded} included ·{' '}
                {rollup.grandTotals.totalMonthsInPeriod - rollup.grandTotals.monthsIncluded} pending/excluded
              </span>
            </div>

            <div
              className={`grid divide-y sm:divide-y-0 sm:divide-x divide-slate-200 ${
                mode === 'QUARTERLY' ? 'grid-cols-1 sm:grid-cols-3' : 'grid-cols-1 sm:grid-cols-2 lg:grid-cols-4'
              }`}
            >
              {rollup.monthSlots.map((slot) => {
                const hasAnySaved = slot.availableProjects.length > 0;
                const selectVal = slot.isExcluded
                  ? '__EXCLUDE__'
                  : slot.isAutoSelected
                  ? '__AUTO__'
                  : slot.selectedProjectId || '__AUTO__';

                return (
                  <div
                    key={slot.monthKey}
                    className={`p-3.5 space-y-2 border-b border-slate-200 last:border-b-0 ${
                      slot.selectedProject ? 'bg-white' : 'bg-slate-50/50'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-semibold text-slate-950 tabular-nums">
                        {slot.shortLabel}
                      </span>
                      <span className="text-[11px] text-slate-500 tabular-nums">
                        {slot.isExcluded
                          ? 'Excluded'
                          : slot.selectedProject
                          ? slot.isAutoSelected
                            ? 'Latest save'
                            : 'Manual pick'
                          : 'Not saved yet'}
                      </span>
                    </div>

                    {hasAnySaved ? (
                      <select
                        aria-label={`Select saved project for ${slot.shortLabel}`}
                        value={selectVal}
                        onChange={(e) => handleMonthPickerChange(slot.monthKey, e.target.value)}
                        className="w-full h-8 px-2 text-xs text-slate-800 bg-slate-50 border border-slate-200 rounded-md focus:outline-none focus:bg-white focus:border-blue-600 truncate cursor-pointer"
                      >
                        <option value="__AUTO__">
                          Auto-latest: {slot.availableProjects[0].name}
                        </option>
                        {slot.availableProjects.map((p) => (
                          <option key={p.id} value={p.id}>
                            {p.name} ({formatSavedDate(p.savedAt || p.createdAt)})
                          </option>
                        ))}
                        <option value="__EXCLUDE__">Exclude {slot.monthName}</option>
                      </select>
                    ) : (
                      <div className="h-8 px-2 flex items-center text-xs text-slate-400 bg-slate-100/70 border border-dashed border-slate-200 rounded-md">
                        No saved project for {slot.monthName}
                      </div>
                    )}

                    {slot.selectedProject && (
                      <div className="flex items-center justify-between text-[11px] text-slate-600 tabular-nums pt-0.5">
                        <span>
                          {slot.jobCount} jobs · <strong className="font-mono text-slate-900">{fmt(slot.totalManhours)} MH</strong>
                        </span>
                        <span
                          className={`font-mono font-semibold ${
                            slot.shortfall === null
                              ? 'text-slate-400'
                              : slot.shortfall < 0
                              ? 'text-rose-700'
                              : slot.shortfall === 0
                              ? 'text-emerald-700'
                              : 'text-amber-800'
                          }`}
                        >
                          {slot.shortfall === null
                            ? 'SF: —'
                            : `SF: ${slot.shortfall > 0 ? '+' : ''}${fmt(slot.shortfall)}`}
                        </span>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>

          {/* Table 1 (Yearly Mode Only): 4-Quarter Summary Table */}
          {mode === 'YEARLY' && (
            <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
                <div>
                  <h2 className="text-sm font-semibold text-slate-950">
                    Quarter-wise Shortfall Rollup ({year})
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Every 3 months grouped across Q1–Q4. Click any quarter to inspect its 3-month detail.
                  </p>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-separate border-spacing-0">
                  <thead>
                    <tr>
                      <th className={`${stickyThClass} py-2.5 pl-4 pr-3`}>Quarter</th>
                      <th className={`${stickyThClass} py-2.5 px-3`}>Coverage</th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Unique Jobs</th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Exp.</th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Inspn</th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Others</th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Meeting</th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Total MH</th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Assigned WH</th>
                      <th className={`${stickyThClass} py-2.5 pl-3 pr-4 text-right`}>Shortfall</th>
                    </tr>
                  </thead>
                  <tbody className="text-sm">
                    {rollup.quarterSummaries.map((qs) => (
                      <tr
                        key={qs.quarter}
                        onClick={() => {
                          setQuarter(qs.quarter);
                          setMode('QUARTERLY');
                        }}
                        className="h-10 bg-white hover:bg-blue-50/50 transition-colors cursor-pointer"
                      >
                        <td className="pl-4 pr-3 font-semibold text-blue-700 border-b border-slate-200/70 whitespace-nowrap">
                          {qs.label}
                        </td>
                        <td className="px-3 text-xs text-slate-600 border-b border-slate-200/70 tabular-nums whitespace-nowrap">
                          {qs.monthsCovered} / {qs.totalMonths} months
                        </td>
                        <td className="px-3 text-right font-mono text-xs text-slate-800 border-b border-slate-200/70 tabular-nums">
                          {qs.jobCount}
                        </td>
                        <td className="px-3 text-right font-mono text-xs text-slate-700 border-b border-slate-200/70 tabular-nums">
                          {fmt(qs.expediting)}
                        </td>
                        <td className="px-3 text-right font-mono text-xs text-slate-700 border-b border-slate-200/70 tabular-nums">
                          {fmt(qs.inspection)}
                        </td>
                        <td className="px-3 text-right font-mono text-xs text-slate-700 border-b border-slate-200/70 tabular-nums">
                          {fmt(qs.others)}
                        </td>
                        <td className="px-3 text-right font-mono text-xs text-slate-700 border-b border-slate-200/70 tabular-nums">
                          {fmt(qs.meeting)}
                        </td>
                        <td className="px-3 text-right font-mono font-bold text-slate-950 border-b border-slate-200/70 tabular-nums">
                          {fmt(qs.totalManhours)}
                        </td>
                        <td className="px-3 text-right font-mono font-semibold text-slate-900 border-b border-slate-200/70 tabular-nums">
                          {qs.assignedWh !== null ? fmt(qs.assignedWh) : <span className="text-slate-400 font-normal">—</span>}
                        </td>
                        <td className="pl-3 pr-4 text-right border-b border-slate-200/70 tabular-nums">
                          {renderShortfallValue(qs.shortfall)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="h-11 font-mono text-xs font-bold text-slate-950">
                      <td className={`${stickyTfootTdClass} pl-4 pr-3 font-sans`}>Annual Total ({year})</td>
                      <td className={`${stickyTfootTdClass} px-3 font-sans font-medium text-slate-600 tabular-nums`}>
                        {rollup.grandTotals.monthsIncluded} / 12 months
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                        {rollup.grandTotals.uniqueJobCount}
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                        {fmt(rollup.grandTotals.expediting)}
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                        {fmt(rollup.grandTotals.inspection)}
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                        {fmt(rollup.grandTotals.others)}
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                        {fmt(rollup.grandTotals.meeting)}
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right text-blue-700 tabular-nums`}>
                        {fmt(rollup.grandTotals.totalManhours)}
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                        {rollup.grandTotals.assignedWh !== null ? fmt(rollup.grandTotals.assignedWh) : '—'}
                      </td>
                      <td className={`${stickyTfootTdClass} pl-3 pr-4 text-right tabular-nums`}>
                        {renderShortfallValue(rollup.grandTotals.shortfall)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          )}

          {/* Table 2: Month-wise Breakdown */}
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h2 className="text-sm font-semibold text-slate-950">
                  Month-wise Breakdown ({rollup.periodLabel})
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Click any saved project name to open its Step 2 fetched data and Step 3 Review &amp; Download snapshot.
                </p>
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-separate border-spacing-0">
                <thead>
                  <tr>
                    <th className={`${stickyThClass} py-2.5 pl-4 pr-3`}>Month</th>
                    <th className={`${stickyThClass} py-2.5 px-3`}>Saved Project</th>
                    <th className={`${stickyThClass} py-2.5 px-3`}>Fetched Sources</th>
                    <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>Jobs</th>
                    <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>Exp.</th>
                    <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>Inspn</th>
                    <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>Others</th>
                    <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>Meeting</th>
                    <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Total MH</th>
                    <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Assigned WH</th>
                    <th className={`${stickyThClass} py-2.5 pl-3 pr-4 text-right`}>Shortfall</th>
                  </tr>
                </thead>
                <tbody className="text-sm">
                  {rollup.monthSlots.map((slot) => {
                    const proj = slot.selectedProject;
                    return (
                      <tr
                        key={slot.monthKey}
                        className={`h-10 transition-colors ${
                          proj ? 'bg-white hover:bg-slate-50' : 'bg-slate-50/40 text-slate-400'
                        }`}
                      >
                        <td className="pl-4 pr-3 font-medium text-slate-900 border-b border-slate-200/70 whitespace-nowrap tabular-nums">
                          {slot.shortLabel}
                        </td>
                        <td className="px-3 border-b border-slate-200/70 max-w-[220px]">
                          {proj ? (
                            <button
                              type="button"
                              disabled={openingId === proj.id}
                              onClick={() => handleOpenSaved(proj.id)}
                              className="inline-flex items-center gap-1.5 text-xs font-semibold text-blue-700 hover:text-blue-900 hover:underline truncate max-w-full cursor-pointer text-left"
                              title={`Open "${proj.name}" (Saved ${formatSavedDate(proj.savedAt || proj.createdAt)})`}
                            >
                              <span className="truncate">
                                {openingId === proj.id ? 'Opening...' : proj.name}
                              </span>
                              <ExternalLink className="w-3 h-3 shrink-0 opacity-70" />
                            </button>
                          ) : (
                            <span className="text-xs text-slate-400">
                              {slot.isExcluded ? 'Excluded' : 'Not saved yet'}
                            </span>
                          )}
                        </td>
                        <td className="px-3 text-xs text-slate-500 border-b border-slate-200/70 max-w-[220px] truncate">
                          {proj ? summarizeSources(proj) : '—'}
                        </td>
                        <td className="px-2.5 text-right font-mono text-xs border-b border-slate-200/70 tabular-nums">
                          {proj ? slot.jobCount : '—'}
                        </td>
                        <td className="px-2.5 text-right font-mono text-xs border-b border-slate-200/70 tabular-nums">
                          {proj ? fmt(slot.expediting) : '—'}
                        </td>
                        <td className="px-2.5 text-right font-mono text-xs border-b border-slate-200/70 tabular-nums">
                          {proj ? fmt(slot.inspection) : '—'}
                        </td>
                        <td className="px-2.5 text-right font-mono text-xs border-b border-slate-200/70 tabular-nums">
                          {proj ? fmt(slot.others) : '—'}
                        </td>
                        <td className="px-2.5 text-right font-mono text-xs border-b border-slate-200/70 tabular-nums">
                          {proj ? fmt(slot.meeting) : '—'}
                        </td>
                        <td className="px-3 text-right font-mono font-bold text-slate-950 border-b border-slate-200/70 tabular-nums">
                          {proj ? fmt(slot.totalManhours) : '—'}
                        </td>
                        <td className="px-3 text-right font-mono font-semibold text-slate-900 border-b border-slate-200/70 tabular-nums">
                          {proj && slot.assignedWh !== null ? fmt(slot.assignedWh) : <span className="text-slate-400 font-normal">—</span>}
                        </td>
                        <td className="pl-3 pr-4 text-right border-b border-slate-200/70 tabular-nums">
                          {renderShortfallValue(proj ? slot.shortfall : null)}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                <tfoot>
                  <tr className="h-11 font-mono text-xs font-bold text-slate-950">
                    <td className={`${stickyTfootTdClass} pl-4 pr-3 font-sans`}>
                      {mode === 'QUARTERLY' ? `Q${quarter} Total` : `Year ${year} Total`}
                    </td>
                    <td className={`${stickyTfootTdClass} px-3 font-sans font-medium text-slate-600`} colSpan={2}>
                      {rollup.grandTotals.monthsIncluded} of {rollup.grandTotals.totalMonthsInPeriod} months included
                    </td>
                    <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums`}>
                      {rollup.grandTotals.uniqueJobCount}
                    </td>
                    <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums`}>
                      {fmt(rollup.grandTotals.expediting)}
                    </td>
                    <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums`}>
                      {fmt(rollup.grandTotals.inspection)}
                    </td>
                    <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums`}>
                      {fmt(rollup.grandTotals.others)}
                    </td>
                    <td className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums`}>
                      {fmt(rollup.grandTotals.meeting)}
                    </td>
                    <td className={`${stickyTfootTdClass} px-3 text-right text-blue-700 tabular-nums`}>
                      {fmt(rollup.grandTotals.totalManhours)}
                    </td>
                    <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                      {rollup.grandTotals.assignedWh !== null ? fmt(rollup.grandTotals.assignedWh) : '—'}
                    </td>
                    <td className={`${stickyTfootTdClass} pl-3 pr-4 text-right tabular-nums`}>
                      {renderShortfallValue(rollup.grandTotals.shortfall)}
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          {/* Table 3: Job-wise Consolidated Shortfall */}
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-col md:flex-row md:items-center justify-between gap-3">
              <div>
                <h2 className="text-sm font-semibold text-slate-950">
                  Job-wise Consolidated Shortfall ({rollup.periodLabel})
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Aggregated across all included monthly snapshots. Negative values indicate shortfall deficit.
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <div className="relative w-full sm:w-52">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={jobSearch}
                    onChange={(e) => setJobSearch(e.target.value)}
                    placeholder="Search job no..."
                    className="w-full h-8 pl-8 pr-3 text-xs text-slate-800 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-blue-600"
                  />
                </div>

                <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
                  {(
                    [
                      { id: 'ALL', label: `All (${jobCounts.all})` },
                      { id: 'ASSIGNED', label: `Assigned (${jobCounts.assigned})` },
                      { id: 'DEFICIT', label: `Deficit (${jobCounts.deficit})` },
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

            <div className="overflow-auto max-h-[520px]">
              {filteredJobRows.length === 0 ? (
                <div className="py-14 text-center text-sm text-slate-500">
                  {rollup.jobRows.length === 0
                    ? `No saved monthly snapshots included for ${rollup.periodLabel}.`
                    : 'No jobs match your search or shortfall filter.'}
                </div>
              ) : (
                <table className="w-full text-left border-separate border-spacing-0">
                  <thead>
                    <tr>
                      <th className={`${stickyThClass} py-2.5 pl-4 pr-3`}>
                        <button
                          type="button"
                          onClick={() => handleSort('jobNumber')}
                          className="inline-flex items-center gap-1 hover:text-slate-950 cursor-pointer"
                        >
                          <span>Job No</span>
                          <ArrowUpDown className="w-3 h-3 text-slate-400" />
                        </button>
                      </th>
                      <th className={`${stickyThClass} py-2.5 px-2.5 text-center`}>Months</th>

                      {mode === 'QUARTERLY'
                        ? rollup.monthSlots.map((slot) => (
                            <React.Fragment key={slot.monthKey}>
                              <th className={`${stickyThClass} py-2.5 px-2 text-right`}>
                                {slot.monthName} MH
                              </th>
                              <th className={`${stickyThClass} py-2.5 px-2 text-right`}>
                                {slot.monthName} SF
                              </th>
                            </React.Fragment>
                          ))
                        : ([1, 2, 3, 4] as QuarterNumber[]).map((q) => (
                            <th key={q} className={`${stickyThClass} py-2.5 px-2.5 text-right`}>
                              Q{q} Shortfall
                            </th>
                          ))}

                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>
                        <button
                          type="button"
                          onClick={() => handleSort('totalMh')}
                          className="inline-flex items-center gap-1 hover:text-slate-950 cursor-pointer"
                        >
                          <span>Period Total MH</span>
                          <ArrowUpDown className="w-3 h-3 text-slate-400" />
                        </button>
                      </th>
                      <th className={`${stickyThClass} py-2.5 px-3 text-right`}>
                        Period Assigned WH
                      </th>
                      <th className={`${stickyThClass} py-2.5 pl-3 pr-4 text-right`}>
                        <button
                          type="button"
                          onClick={() => handleSort('shortfall')}
                          className="inline-flex items-center gap-1 hover:text-slate-950 cursor-pointer"
                        >
                          <span>Period Shortfall</span>
                          <ArrowUpDown className="w-3 h-3 text-slate-400" />
                        </button>
                      </th>
                    </tr>
                  </thead>

                  <tbody className="text-sm">
                    {filteredJobRows.map((row) => {
                      const isDeficit = row.periodShortfall !== null && row.periodShortfall < 0;
                      const isActiveRow = row.periodTotalManhours > 0 || row.periodAssignedWh !== null;
                      return (
                        <tr
                          key={row.jobNumber}
                          className={`h-10 transition-colors ${
                            isDeficit
                              ? 'bg-rose-50/40 hover:bg-rose-50/75'
                              : isActiveRow
                              ? 'bg-amber-50/45 hover:bg-amber-50/80'
                              : 'bg-white hover:bg-slate-50'
                          }`}
                        >
                          <td className="pl-4 pr-3 font-mono font-bold text-slate-950 border-b border-slate-200/70 whitespace-nowrap tabular-nums">
                            {row.jobNumber}
                          </td>
                          <td className="px-2.5 text-center font-mono text-xs text-slate-600 border-b border-slate-200/70 tabular-nums">
                            {row.monthsActive}
                          </td>

                          {mode === 'QUARTERLY'
                            ? rollup.monthSlots.map((slot) => {
                                const cell = row.byMonth[slot.monthKey];
                                return (
                                  <React.Fragment key={slot.monthKey}>
                                    <td className="px-2 text-right font-mono text-xs text-slate-700 border-b border-slate-200/70 tabular-nums">
                                      {cell?.hasData ? fmt(cell.totalManhours) : <span className="text-slate-300">—</span>}
                                    </td>
                                    <td className="px-2 text-right border-b border-slate-200/70 tabular-nums">
                                      {cell?.hasData ? (
                                        renderShortfallValue(cell.shortfall, true)
                                      ) : (
                                        <span className="font-mono text-xs text-slate-300">—</span>
                                      )}
                                    </td>
                                  </React.Fragment>
                                );
                              })
                            : ([1, 2, 3, 4] as QuarterNumber[]).map((q) => {
                                const qCell = row.byQuarter[q];
                                return (
                                  <td
                                    key={q}
                                    className="px-2.5 text-right border-b border-slate-200/70 tabular-nums"
                                  >
                                    {qCell?.hasData ? (
                                      renderShortfallValue(qCell.shortfall, true)
                                    ) : (
                                      <span className="font-mono text-xs text-slate-300">—</span>
                                    )}
                                  </td>
                                );
                              })}

                          <td className="px-3 text-right font-mono font-bold text-blue-700 border-b border-slate-200/70 tabular-nums">
                            {fmt(row.periodTotalManhours)}
                          </td>
                          <td className="px-3 text-right font-mono font-semibold text-slate-900 border-b border-slate-200/70 tabular-nums">
                            {row.periodAssignedWh !== null ? (
                              fmt(row.periodAssignedWh)
                            ) : (
                              <span className="text-slate-400 font-normal">—</span>
                            )}
                          </td>
                          <td className="pl-3 pr-4 text-right border-b border-slate-200/70 tabular-nums">
                            {renderShortfallValue(row.periodShortfall)}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>

                  <tfoot>
                    <tr className="h-11 font-mono text-xs font-bold text-slate-950">
                      <td className={`${stickyTfootTdClass} pl-4 pr-3 font-sans`}>
                        Grand Total
                        {jobFilter !== 'ALL' || jobSearch.trim() ? (
                          <span className="ml-1 font-normal text-slate-500">
                            (all {rollup.jobRows.length})
                          </span>
                        ) : null}
                      </td>
                      <td className={`${stickyTfootTdClass} px-2.5 text-center tabular-nums`}>
                        {rollup.grandTotals.monthsIncluded}
                      </td>

                      {mode === 'QUARTERLY'
                        ? rollup.monthSlots.map((slot) => (
                            <React.Fragment key={slot.monthKey}>
                              <td className={`${stickyTfootTdClass} px-2 text-right tabular-nums`}>
                                {slot.selectedProject ? fmt(slot.totalManhours) : '—'}
                              </td>
                              <td className={`${stickyTfootTdClass} px-2 text-right tabular-nums`}>
                                {slot.selectedProject ? renderShortfallValue(slot.shortfall, true) : '—'}
                              </td>
                            </React.Fragment>
                          ))
                        : rollup.quarterSummaries.map((qs) => (
                            <td
                              key={qs.quarter}
                              className={`${stickyTfootTdClass} px-2.5 text-right tabular-nums`}
                            >
                              {qs.monthsCovered > 0 ? renderShortfallValue(qs.shortfall, true) : '—'}
                            </td>
                          ))}

                      <td className={`${stickyTfootTdClass} px-3 text-right text-blue-700 tabular-nums`}>
                        {fmt(rollup.grandTotals.totalManhours)}
                      </td>
                      <td className={`${stickyTfootTdClass} px-3 text-right tabular-nums`}>
                        {rollup.grandTotals.assignedWh !== null ? fmt(rollup.grandTotals.assignedWh) : '—'}
                      </td>
                      <td className={`${stickyTfootTdClass} pl-3 pr-4 text-right tabular-nums`}>
                        {renderShortfallValue(rollup.grandTotals.shortfall)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              )}
            </div>
          </div>
        </>
      )}
    </div>
  );
};
