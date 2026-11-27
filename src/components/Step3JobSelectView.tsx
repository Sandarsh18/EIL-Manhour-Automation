import React, { useState, useMemo } from 'react';
import {
  Search,
  ArrowLeft,
  ArrowRight,
  CheckSquare,
  Square,
  Loader2,
  SlidersHorizontal,
  Calendar,
} from 'lucide-react';
import { JobReconciliationSummary, SavedProjectSourceInfo } from '../types/eil.ts';
import { getValueBadgeClass, hasJobActivityData } from '../utils/eilHighlight.ts';

interface Step3JobSelectViewProps {
  reconciliation: JobReconciliationSummary | null;
  selectedJobs: string[];
  evaluationMonth: string;
  sourceInfo?: SavedProjectSourceInfo | null;
  activeProjectName?: string | null;
  canRecalculate?: boolean;
  onSelectedJobsChange: (jobs: string[]) => void;
  onSwitchMonth?: (month: string) => void;
  onOpenColumnsDrawer?: () => void;
  onGoToReview?: () => void;
  onBack: () => void;
  onProceed: () => void;
  isRunning?: boolean;
}

type SourceFilter = 'ALL' | 'BOTH' | 'EXCEL1' | 'EXCEL2';
type ActivityFilter = 'ALL' | 'HAS_DATA' | 'EMPTY';

const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function formatMonthLabel(ym: string): string {
  const m = ym.match(/^(\d{4})-(\d{2})$/);
  if (!m) return ym;
  const idx = parseInt(m[2], 10) - 1;
  return `${MONTH_NAMES[idx] || m[2]} ${m[1]}`;
}

export const Step3JobSelectView: React.FC<Step3JobSelectViewProps> = ({
  reconciliation,
  selectedJobs,
  evaluationMonth,
  sourceInfo = null,
  activeProjectName = null,
  canRecalculate = true,
  onSelectedJobsChange,
  onSwitchMonth,
  onOpenColumnsDrawer,
  onGoToReview,
  onBack,
  onProceed,
  isRunning = false,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [sourceFilter, setSourceFilter] = useState<SourceFilter>('ALL');
  const [activityFilter, setActivityFilter] = useState<ActivityFilter>('ALL');

  const jobs = reconciliation?.jobs || [];

  const counts = useMemo(() => {
    let both = 0;
    let excel1Only = 0;
    let excel2Only = 0;
    let withData = 0;
    let empty = 0;
    for (const j of jobs) {
      if (j.inExcel1 && j.inExcel2) both++;
      else if (j.inExcel1) excel1Only++;
      else if (j.inExcel2) excel2Only++;

      if (hasJobActivityData(j)) withData++;
      else empty++;
    }
    return { all: jobs.length, both, excel1Only, excel2Only, withData, empty };
  }, [jobs]);

  const filteredJobs = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return jobs.filter((job) => {
      if (sourceFilter === 'BOTH' && !(job.inExcel1 && job.inExcel2)) return false;
      if (sourceFilter === 'EXCEL1' && !(job.inExcel1 && !job.inExcel2)) return false;
      if (sourceFilter === 'EXCEL2' && !(!job.inExcel1 && job.inExcel2)) return false;

      const hasData = hasJobActivityData(job);
      if (activityFilter === 'HAS_DATA' && !hasData) return false;
      if (activityFilter === 'EMPTY' && hasData) return false;

      if (q) {
        const matchJob = job.jobNumber.toLowerCase().includes(q);
        const matchFoi = (job.foiNumber || '').toLowerCase().includes(q);
        if (!matchJob && !matchFoi) return false;
      }
      return true;
    });
  }, [jobs, searchQuery, sourceFilter, activityFilter]);

  const selectedSet = useMemo(() => new Set(selectedJobs), [selectedJobs]);

  const toggleJob = (jobNo: string) => {
    if (selectedSet.has(jobNo)) {
      onSelectedJobsChange(selectedJobs.filter((j) => j !== jobNo));
    } else {
      onSelectedJobsChange([...selectedJobs, jobNo]);
    }
  };

  const selectAllFiltered = () => {
    const next = new Set(selectedJobs);
    filteredJobs.forEach((j) => next.add(j.jobNumber));
    onSelectedJobsChange(Array.from(next));
  };

  const clearSelection = () => {
    onSelectedJobsChange([]);
  };

  const resetFilters = () => {
    setSearchQuery('');
    setSourceFilter('ALL');
    setActivityFilter('ALL');
  };

  const allFilteredSelected =
    filteredJobs.length > 0 && filteredJobs.every((j) => selectedSet.has(j.jobNumber));

  const toggleAllFiltered = () => {
    if (allFilteredSelected) {
      const filteredSet = new Set(filteredJobs.map((j) => j.jobNumber));
      onSelectedJobsChange(selectedJobs.filter((j) => !filteredSet.has(j)));
    } else {
      selectAllFiltered();
    }
  };

  const getSourceLabel = (in1: boolean, in2: boolean, e1Rows: number, e2Rows: number) => {
    if (in1 && in2) return `Both · Report (${e1Rows}) · Call Logs (${e2Rows})`;
    if (in1) return `Consolidated Report (${e1Rows})`;
    return `Call Logs (${e2Rows})`;
  };

  const canProceed = canRecalculate && selectedJobs.length > 0 && !isRunning;
  const fetchedSourcesList = [
    sourceInfo?.excel1 ? { label: 'Consolidated Report', info: sourceInfo.excel1 } : null,
    sourceInfo?.excel2 ? { label: 'PM Call Logs', info: sourceInfo.excel2 } : null,
    sourceInfo?.excel3 ? { label: 'Master Template', info: sourceInfo.excel3 } : null,
  ].filter(Boolean) as Array<{ label: string; info: NonNullable<SavedProjectSourceInfo['excel1']> }>;

  const excel2Jobs = useMemo(() => jobs.filter((j) => j.inExcel2), [jobs]);
  const activeExcel2Count = useMemo(
    () => excel2Jobs.filter((j) => (j.excel2EligibleRowCount || 0) > 0).length,
    [excel2Jobs]
  );
  const suggestedMonth = reconciliation?.suggestedEvaluationMonth || null;
  const showMonthMismatchNotice =
    excel2Jobs.length > 0 && activeExcel2Count === 0 && Boolean(suggestedMonth && suggestedMonth !== evaluationMonth);

  const stickyThClass =
    'sticky top-0 z-20 bg-slate-50 border-b border-slate-200 shadow-[0_1px_0_0_#e2e8f0] text-xs font-medium text-slate-600 whitespace-nowrap';

  return (
    <div className="max-w-5xl mx-auto space-y-5">
      {/* Header Row */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div>
          <div className="flex flex-wrap items-center gap-2">
            <h1 className="text-2xl font-bold text-slate-900 tracking-tight">Select Jobs</h1>
            {activeProjectName && (
              <span className="text-xs font-medium text-slate-600">
                · {activeProjectName}
              </span>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-1 tabular-nums">
            <span>{jobs.length} found</span>
            <span aria-hidden="true">·</span>
            <span className="font-medium text-amber-800">{counts.withData} with data</span>
            <span aria-hidden="true">·</span>
            <span className="font-medium text-slate-800">{selectedJobs.length} selected</span>
            <span aria-hidden="true">·</span>
            <span>Month {evaluationMonth}</span>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {onOpenColumnsDrawer && canRecalculate && (
            <button
              type="button"
              onClick={onOpenColumnsDrawer}
              className="h-10 px-3.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <SlidersHorizontal className="w-3.5 h-3.5 text-slate-500" />
              <span>Edit Columns</span>
            </button>
          )}
          {onGoToReview && (
            <button
              type="button"
              onClick={onGoToReview}
              className="h-10 px-3.5 text-xs font-medium text-slate-800 bg-white hover:bg-slate-50 border border-slate-300 rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <span>Open Review Table</span>
              <ArrowRight className="w-3.5 h-3.5 text-slate-500" />
            </button>
          )}
          {canRecalculate && (
            <button
              type="button"
              id="calculate-selected-top-btn"
              disabled={!canProceed}
              onClick={onProceed}
              className={`h-10 px-5 text-sm font-medium rounded-lg flex items-center justify-center gap-2 transition-colors whitespace-nowrap shrink-0 ${
                canProceed
                  ? 'bg-blue-700 hover:bg-blue-800 text-white cursor-pointer'
                  : 'bg-slate-200 text-slate-400 cursor-not-allowed'
              }`}
            >
              {isRunning ? (
                <>
                  <Loader2 className="w-4 h-4 animate-spin" />
                  <span>Calculating...</span>
                </>
              ) : (
                <>
                  <span>Calculate Selected ({selectedJobs.length})</span>
                  <ArrowRight className="w-4 h-4" />
                </>
              )}
            </button>
          )}
        </div>
      </div>

      {/* Fetched Source Provenance Strip */}
      {fetchedSourcesList.length > 0 && (
        <div className="px-4 py-2.5 bg-white border border-slate-200 rounded-xl flex flex-wrap items-center justify-between gap-x-4 gap-y-1.5 text-xs text-slate-600">
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1 tabular-nums">
            <span className="font-semibold text-slate-900">Fetched from:</span>
            {fetchedSourcesList.map((src, idx) => (
              <React.Fragment key={src.info.workbookType}>
                {idx > 0 && <span aria-hidden="true" className="text-slate-300">·</span>}
                <span>
                  <span className="text-slate-500">{src.label}:</span>{' '}
                  <strong className="font-medium text-slate-900">{src.info.fileName}</strong>
                  {src.info.selectedSheet ? (
                    <span className="text-slate-500"> [{src.info.selectedSheet}]</span>
                  ) : null}
                  {src.info.rowCount > 0 ? (
                    <span className="text-slate-500"> ({src.info.rowCount} rows)</span>
                  ) : null}
                </span>
              </React.Fragment>
            ))}
          </div>
          {!canRecalculate && (
            <span className="text-slate-500">Saved source info (read-only snapshot)</span>
          )}
        </div>
      )}

      {/* Contextual Month Mismatch Notice (only shown when Call Log dates belong to another month) */}
      {showMonthMismatchNotice && suggestedMonth && (
        <div className="px-4 py-2.5 bg-amber-50 border border-amber-200 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs text-amber-900">
          <div className="flex items-center gap-2">
            <Calendar className="w-4 h-4 text-amber-700 shrink-0" />
            <span>
              Call Log dates are in <strong className="font-semibold">{formatMonthLabel(suggestedMonth)}</strong>, not {formatMonthLabel(evaluationMonth)}.
            </span>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {onSwitchMonth && (
              <button
                type="button"
                onClick={() => onSwitchMonth(suggestedMonth)}
                className="h-7 px-3 text-xs font-medium bg-amber-700 hover:bg-amber-800 text-white rounded-md transition-colors cursor-pointer whitespace-nowrap"
              >
                Switch to {formatMonthLabel(suggestedMonth)}
              </button>
            )}
            {onOpenColumnsDrawer && (
              <button
                type="button"
                onClick={onOpenColumnsDrawer}
                className="h-7 px-2.5 text-xs font-medium text-amber-900 hover:bg-amber-100 rounded-md transition-colors cursor-pointer whitespace-nowrap"
              >
                Check Columns
              </button>
            )}
          </div>
        </div>
      )}

      {/* Compact Filter & Search Toolbar */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="p-3.5 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative w-full sm:w-56">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search job or FOI..."
                className="w-full h-9 pl-9 pr-3 text-xs text-slate-800 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-blue-600"
              />
            </div>

            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
              {(
                [
                  { id: 'ALL', label: `All (${counts.all})` },
                  { id: 'BOTH', label: `Both (${counts.both})` },
                  { id: 'EXCEL1', label: `Excel 1 (${counts.excel1Only})` },
                  { id: 'EXCEL2', label: `Excel 2 (${counts.excel2Only})` },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setSourceFilter(tab.id)}
                  className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap tabular-nums cursor-pointer ${
                    sourceFilter === tab.id
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>

            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
              {(
                [
                  { id: 'ALL', label: 'Any' },
                  { id: 'HAS_DATA', label: `Has Data (${counts.withData})` },
                  { id: 'EMPTY', label: `Empty (${counts.empty})` },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setActivityFilter(tab.id)}
                  className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap tabular-nums cursor-pointer ${
                    activityFilter === tab.id
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={selectAllFiltered}
              disabled={filteredJobs.length === 0}
              className="h-8 px-3 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
            >
              Select Shown
            </button>
            <button
              type="button"
              onClick={clearSelection}
              disabled={selectedJobs.length === 0}
              className="h-8 px-3 text-xs font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg transition-colors whitespace-nowrap disabled:opacity-40 cursor-pointer"
            >
              Clear
            </button>
          </div>
        </div>

        {/* High-Density Job Table with Frozen Column Headers */}
        <div className="overflow-auto max-h-[calc(100vh-300px)] min-h-[300px]">
          {filteredJobs.length === 0 ? (
            <div className="py-16 text-center text-sm text-slate-500 space-y-2">
              <p>
                {jobs.length === 0
                  ? 'No valid job numbers were found in the uploaded files.'
                  : 'No jobs match your current search or filter.'}
              </p>
              {jobs.length > 0 && (
                <button
                  type="button"
                  onClick={resetFilters}
                  className="h-8 px-3 text-xs font-medium text-blue-700 bg-blue-50 hover:bg-blue-100 rounded-lg transition-colors cursor-pointer"
                >
                  Show all jobs
                </button>
              )}
            </div>
          ) : (
            <table className="w-full text-left border-separate border-spacing-0">
              <thead>
                <tr>
                  <th className={`${stickyThClass} w-12 py-2.5 pl-4 pr-2`}>
                    <button
                      type="button"
                      onClick={toggleAllFiltered}
                      className="text-slate-500 hover:text-blue-700 flex items-center cursor-pointer"
                      aria-label="Toggle all visible jobs"
                    >
                      {allFilteredSelected ? (
                        <CheckSquare className="w-4 h-4 text-blue-700" />
                      ) : (
                        <Square className="w-4 h-4" />
                      )}
                    </button>
                  </th>
                  <th className={`${stickyThClass} py-2.5 px-3`}>Job No</th>
                  <th className={`${stickyThClass} py-2.5 px-3`}>FOI Number</th>
                  <th className={`${stickyThClass} py-2.5 px-3`}>Source</th>
                  <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Rows</th>
                  <th className={`${stickyThClass} py-2.5 pl-3 pr-4`}>Call Log Activity ({evaluationMonth})</th>
                </tr>
              </thead>
              <tbody className="text-sm">
                {filteredJobs.map((job) => {
                  const isChecked = selectedSet.has(job.jobNumber);
                  const hasData = hasJobActivityData(job);
                  const totalRows = job.excel1RowCount + job.excel2RowCount;
                  const activeCalls = job.excel2EligibleRowCount || 0;

                  const rowBgClass = isChecked
                    ? 'bg-blue-100/70 hover:bg-blue-100'
                    : hasData
                    ? 'bg-amber-100/75 hover:bg-amber-100'
                    : 'bg-white hover:bg-slate-50';

                  const borderClass = hasData && !isChecked ? 'border-b border-amber-200/80' : 'border-b border-slate-200/70';

                  return (
                    <tr
                      key={job.jobNumber}
                      onClick={() => toggleJob(job.jobNumber)}
                      className={`h-10 transition-colors cursor-pointer ${rowBgClass}`}
                    >
                      <td className={`pl-4 pr-2 ${borderClass}`}>
                        {isChecked ? (
                          <CheckSquare className="w-4 h-4 text-blue-700" />
                        ) : (
                          <Square className={`w-4 h-4 ${hasData ? 'text-amber-600' : 'text-slate-500'}`} />
                        )}
                      </td>
                      <td
                        className={`px-3 font-mono tabular-nums whitespace-nowrap ${borderClass} ${
                          hasData || isChecked ? 'font-bold text-slate-950' : 'font-semibold text-slate-800'
                        }`}
                      >
                        {job.jobNumber}
                      </td>
                      <td
                        className={`px-3 font-mono text-xs tabular-nums ${borderClass} ${
                          hasData && job.foiNumber ? 'text-slate-900 font-medium' : 'text-slate-600'
                        }`}
                      >
                        {job.foiNumber || '—'}
                      </td>
                      <td
                        className={`px-3 text-xs whitespace-nowrap ${borderClass} ${
                          hasData ? 'text-slate-900 font-semibold' : 'text-slate-700 font-medium'
                        }`}
                      >
                        {getSourceLabel(job.inExcel1, job.inExcel2, job.excel1RowCount, job.excel2RowCount)}
                      </td>
                      <td className={`px-3 text-right tabular-nums ${borderClass}`}>
                        {hasData ? (
                          <span className={getValueBadgeClass(totalRows)}>{totalRows}</span>
                        ) : (
                          <span className="font-mono text-xs font-medium text-slate-600">{totalRows}</span>
                        )}
                      </td>
                      <td className={`pl-3 pr-4 text-xs whitespace-nowrap ${borderClass}`}>
                        {!job.inExcel2 ? (
                          <span className="text-slate-800 font-medium">Orders in report</span>
                        ) : activeCalls > 0 ? (
                          <span className="inline-flex items-center px-2 py-0.5 rounded-md bg-emerald-100 border border-emerald-300 text-emerald-950 font-semibold tabular-nums">
                            {activeCalls} active call{activeCalls === 1 ? '' : 's'}
                          </span>
                        ) : (
                          <span className="text-slate-600">No calls in month · 0 MH</span>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>
      </div>

      {/* Bottom Bar */}
      <div className="flex items-center justify-between gap-3 pt-1">
        <button
          type="button"
          onClick={onBack}
          className="h-10 px-4 text-sm font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-2 transition-colors cursor-pointer"
        >
          <ArrowLeft className="w-4 h-4" />
          <span>Back</span>
        </button>

        <button
          type="button"
          id="calculate-selected-btn"
          disabled={!canProceed}
          onClick={onProceed}
          className={`h-10 px-5 text-sm font-medium rounded-lg flex items-center gap-2 transition-colors whitespace-nowrap ${
            canProceed
              ? 'bg-blue-700 hover:bg-blue-800 text-white cursor-pointer'
              : 'bg-slate-200 text-slate-400 cursor-not-allowed'
          }`}
        >
          {isRunning ? (
            <>
              <Loader2 className="w-4 h-4 animate-spin" />
              <span>Calculating...</span>
            </>
          ) : (
            <>
              <span>Calculate Selected ({selectedJobs.length})</span>
              <ArrowRight className="w-4 h-4" />
            </>
          )}
        </button>
      </div>
    </div>
  );
};
