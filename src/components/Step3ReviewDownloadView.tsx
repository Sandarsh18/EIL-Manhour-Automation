import React, { useState, useMemo, useEffect } from 'react';
import {
  Download,
  ArrowLeft,
  Search,
  Eye,
  Pencil,
  Trash2,
  Check,
  X,
  Loader2,
  SlidersHorizontal,
  Calendar,
  Save,
} from 'lucide-react';
import { ReviewItem } from '../types/eil.ts';
import { CalculationEvidenceModal } from './CalculationEvidenceModal.tsx';
import {
  isPresentValue,
  formatDisplayValue,
  getValueBadgeClass,
  hasReviewItemData,
} from '../utils/eilHighlight.ts';

type DataFilter = 'ALL' | 'HAS_DATA' | 'EMPTY';

interface Step3ReviewDownloadViewProps {
  reviewItems: Record<string, ReviewItem>;
  evaluationMonth: string;
  suggestedEvaluationMonth?: string | null;
  activeProjectName?: string | null;
  activeProjectSavedAt?: string | null;
  hasSourceWorkbooks?: boolean;
  onUpdateItem: (jobNumber: string, updates: Partial<ReviewItem>) => Promise<void>;
  onDeleteItem: (jobNumber: string) => Promise<void>;
  onDownloadExcel: () => Promise<string | null>;
  onOpenSaveModal?: () => void;
  onRenameActiveProject?: (newName: string) => Promise<void>;
  onSwitchMonth?: (month: string) => void;
  onOpenColumnsDrawer?: () => void;
  onBack: () => void;
  isDownloading?: boolean;
}

const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function formatMonthLabel(ym: string): string {
  const m = ym.match(/^(\d{4})-(\d{2})$/);
  if (!m) return ym;
  const idx = parseInt(m[2], 10) - 1;
  return `${MONTH_NAMES[idx] || m[2]} ${m[1]}`;
}

function parseOptionalAssignedWh(raw: string | number | null | undefined): number | null {
  if (raw === null || raw === undefined) return null;
  const s = String(raw).trim();
  if (s === '') return null;
  const num = Number(s);
  if (Number.isNaN(num) || num < 0) return null;
  return Math.round(num * 100) / 100;
}

function computeShortfall(assignedWh: number | null, total: number): number | null {
  if (assignedWh === null) return null;
  return Math.round((assignedWh - (Number(total) || 0)) * 100) / 100;
}

export const Step3ReviewDownloadView: React.FC<Step3ReviewDownloadViewProps> = ({
  reviewItems,
  evaluationMonth,
  suggestedEvaluationMonth = null,
  activeProjectName = null,
  activeProjectSavedAt = null,
  hasSourceWorkbooks = true,
  onUpdateItem,
  onDeleteItem,
  onDownloadExcel,
  onOpenSaveModal,
  onRenameActiveProject,
  onSwitchMonth,
  onOpenColumnsDrawer,
  onBack,
  isDownloading = false,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [dataFilter, setDataFilter] = useState<DataFilter>('ALL');
  const [evidenceJob, setEvidenceJob] = useState<ReviewItem | null>(null);
  const [editingJobNo, setEditingJobNo] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState<{
    runningOrders: string;
    fd: string;
    ocsDone: string;
    expediting: string;
    inspection: string;
    others: string;
    meeting: string;
    assignedWh: string;
    auditNotes: string;
  } | null>(null);
  const [assignedDrafts, setAssignedDrafts] = useState<Record<string, string>>({});
  const [savingRow, setSavingRow] = useState(false);
  const [lastDownloadedFile, setLastDownloadedFile] = useState<string | null>(null);

  // Inline rename for currently open saved snapshot
  const [renamingSnapshot, setRenamingSnapshot] = useState(false);
  const [snapshotNameDraft, setSnapshotNameDraft] = useState('');
  const [savingSnapshotName, setSavingSnapshotName] = useState(false);

  // Sync local assignedWh draft cache whenever incoming reviewItems change (e.g. after loading a project)
  useEffect(() => {
    setAssignedDrafts({});
  }, [activeProjectName, evaluationMonth]);

  const itemsList = useMemo(() => {
    return (Object.values(reviewItems || {}) as ReviewItem[])
      .filter(
        (item): item is ReviewItem =>
          Boolean(item && typeof item === 'object' && typeof item.jobNumber === 'string' && item.jobNumber.trim().length > 0)
      )
      .sort((a, b) => (a.jobNumber || '').localeCompare(b.jobNumber || ''));
  }, [reviewItems]);

  const getEffectiveAssignedWh = (item: ReviewItem): number | null => {
    if (Object.prototype.hasOwnProperty.call(assignedDrafts, item.jobNumber)) {
      return parseOptionalAssignedWh(assignedDrafts[item.jobNumber]);
    }
    return parseOptionalAssignedWh(item.assignedWh);
  };

  const dataCounts = useMemo(() => {
    let hasData = 0;
    for (const item of itemsList) {
      const effectiveAwh = Object.prototype.hasOwnProperty.call(assignedDrafts, item.jobNumber)
        ? parseOptionalAssignedWh(assignedDrafts[item.jobNumber])
        : parseOptionalAssignedWh(item.assignedWh);
      if (hasReviewItemData({ ...item, assignedWh: effectiveAwh })) hasData++;
    }
    return {
      all: itemsList.length,
      hasData,
      empty: itemsList.length - hasData,
    };
  }, [itemsList, assignedDrafts]);

  const filteredItems = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return itemsList.filter((item) => {
      const effectiveAwh = Object.prototype.hasOwnProperty.call(assignedDrafts, item.jobNumber)
        ? parseOptionalAssignedWh(assignedDrafts[item.jobNumber])
        : parseOptionalAssignedWh(item.assignedWh);
      const populated = hasReviewItemData({ ...item, assignedWh: effectiveAwh });
      if (dataFilter === 'HAS_DATA' && !populated) return false;
      if (dataFilter === 'EMPTY' && populated) return false;

      if (q) {
        const matchJob = item.jobNumber.toLowerCase().includes(q);
        const matchFoi = (item.foiNumber || '').toLowerCase().includes(q);
        if (!matchJob && !matchFoi) return false;
      }
      return true;
    });
  }, [itemsList, searchQuery, dataFilter, assignedDrafts]);

  const totals = useMemo(() => {
    return itemsList.reduce(
      (acc, item) => {
        acc.runningOrders += Number(item.runningOrders) || 0;
        acc.fd += Number(item.fd) || 0;
        acc.ocsDone += Number(item.ocsDone) || 0;
        acc.expediting += Number(item.expediting) || 0;
        acc.inspection += Number(item.inspection) || 0;
        acc.others += Number(item.others) || 0;
        acc.meeting += Number(item.meeting) || 0;
        acc.total += Number(item.total) || 0;

        const awh = Object.prototype.hasOwnProperty.call(assignedDrafts, item.jobNumber)
          ? parseOptionalAssignedWh(assignedDrafts[item.jobNumber])
          : parseOptionalAssignedWh(item.assignedWh);
        if (awh !== null) {
          acc.hasAnyAssigned = true;
          acc.assignedWh += awh;
          acc.shortfall += awh - (Number(item.total) || 0);
        }
        return acc;
      },
      {
        runningOrders: 0,
        fd: 0,
        ocsDone: 0,
        expediting: 0,
        inspection: 0,
        others: 0,
        meeting: 0,
        total: 0,
        assignedWh: 0,
        shortfall: 0,
        hasAnyAssigned: false,
      }
    );
  }, [itemsList, assignedDrafts]);

  const fmt = (n: number) => {
    const rounded = Math.round((Number(n) || 0) * 100) / 100;
    return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(2).replace(/0$/, '');
  };

  const renderShortfallBadge = (sf: number | null) => {
    if (sf === null) {
      return (
        <span className="inline-flex items-center justify-end min-w-[42px] px-2 py-0.5 text-slate-400 font-mono text-xs">
          —
        </span>
      );
    }
    if (sf < 0) {
      return (
        <span className="inline-flex items-center justify-end min-w-[46px] px-2 py-0.5 rounded-md bg-rose-100 border border-rose-300 text-rose-900 font-bold font-mono text-xs shadow-2xs">
          {fmt(sf)}
        </span>
      );
    }
    if (sf === 0) {
      return (
        <span className="inline-flex items-center justify-end min-w-[46px] px-2 py-0.5 rounded-md bg-emerald-100 border border-emerald-300 text-emerald-900 font-bold font-mono text-xs shadow-2xs">
          0
        </span>
      );
    }
    return (
      <span className="inline-flex items-center justify-end min-w-[46px] px-2 py-0.5 rounded-md bg-amber-200/85 border border-amber-400 text-slate-950 font-bold font-mono text-xs shadow-2xs">
        {fmt(sf)}
      </span>
    );
  };

  const startEdit = (item: ReviewItem) => {
    const currentAwh = getEffectiveAssignedWh(item);
    setEditingJobNo(item.jobNumber);
    setEditDraft({
      runningOrders: String(item.runningOrders ?? 0),
      fd: String(item.fd ?? 0),
      ocsDone: String(item.ocsDone ?? 0),
      expediting: String(item.expediting ?? 0),
      inspection: String(item.inspection ?? 0),
      others: String(item.others ?? 0),
      meeting: String(item.meeting ?? 0),
      assignedWh: currentAwh !== null ? String(currentAwh) : '',
      auditNotes: item.auditNotes || '',
    });
  };

  const cancelEdit = () => {
    setEditingJobNo(null);
    setEditDraft(null);
  };

  const saveEdit = async (item: ReviewItem) => {
    if (!editDraft) return;
    setSavingRow(true);
    try {
      const runningOrders = parseFloat(editDraft.runningOrders) || 0;
      const fd = parseFloat(editDraft.fd) || 0;
      const ocsDone = parseFloat(editDraft.ocsDone) || 0;
      const expediting = parseFloat(editDraft.expediting) || 0;
      const inspection = parseFloat(editDraft.inspection) || 0;
      const others = parseFloat(editDraft.others) || 0;
      const meeting = parseFloat(editDraft.meeting) || 0;
      const assignedWh = parseOptionalAssignedWh(editDraft.assignedWh);

      await onUpdateItem(item.jobNumber, {
        runningOrders,
        fd,
        ocsDone,
        expediting,
        inspection,
        others,
        meeting,
        assignedWh,
        isOverridden: true,
        overriddenFields: {
          ...item.overriddenFields,
          runningOrders,
          fd,
          ocsDone,
          expediting,
          inspection,
          others,
          meeting,
        },
        auditNotes: editDraft.auditNotes.trim(),
        approvalStatus: 'APPROVED',
      });
      setAssignedDrafts((prev) => {
        const next = { ...prev };
        delete next[item.jobNumber];
        return next;
      });
      setEditingJobNo(null);
      setEditDraft(null);
    } finally {
      setSavingRow(false);
    }
  };

  const handleMeetingBlur = async (item: ReviewItem, rawValue: string) => {
    const nextVal = Math.max(0, parseFloat(rawValue) || 0);
    if (nextVal === (Number(item.meeting) || 0)) return;
    await onUpdateItem(item.jobNumber, {
      meeting: nextVal,
      overriddenFields: {
        ...item.overriddenFields,
        meeting: nextVal,
      },
      approvalStatus: 'APPROVED',
    });
  };

  const handleAssignedWhCommit = async (item: ReviewItem, rawValue: string) => {
    const nextVal = parseOptionalAssignedWh(rawValue);
    const prevVal = parseOptionalAssignedWh(item.assignedWh);

    setAssignedDrafts((prev) => {
      const next = { ...prev };
      delete next[item.jobNumber];
      return next;
    });

    if (nextVal === prevVal) return;

    await onUpdateItem(item.jobNumber, {
      assignedWh: nextVal,
      approvalStatus: item.approvalStatus === 'BLOCKED' ? 'BLOCKED' : 'APPROVED',
    });
  };

  const handleDownload = async () => {
    const fileName = await onDownloadExcel();
    if (fileName) {
      setLastDownloadedFile(fileName);
    }
  };

  const handleCommitSnapshotRename = async () => {
    if (!onRenameActiveProject) return;
    const trimmed = snapshotNameDraft.trim();
    if (!trimmed || trimmed === activeProjectName) {
      setRenamingSnapshot(false);
      return;
    }
    setSavingSnapshotName(true);
    try {
      await onRenameActiveProject(trimmed);
      setRenamingSnapshot(false);
    } finally {
      setSavingSnapshotName(false);
    }
  };

  const canDownload = itemsList.length > 0 && !isDownloading;

  const excel2CallRowCount = useMemo(
    () => itemsList.reduce((sum, item) => sum + (item.sourceCallsExcel2?.length || 0), 0),
    [itemsList]
  );
  const showZeroExcel2Notice =
    excel2CallRowCount > 0 && totals.inspection === 0 && totals.others === 0;

  const stickyThClass =
    'sticky top-0 z-20 bg-slate-50 border-b border-slate-200 shadow-[0_1px_0_0_#e2e8f0] text-xs font-medium text-slate-600 whitespace-nowrap';
  const stickyTfootTdClass =
    'sticky bottom-0 z-20 bg-slate-50 border-t border-slate-200 shadow-[0_-1px_0_0_#e2e8f0]';

  const isFilteredView = dataFilter !== 'ALL' || searchQuery.trim().length > 0;

  return (
    <div className="max-w-7xl mx-auto space-y-5">
      {/* Header Row */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div className="min-w-0">
          <div className="flex flex-wrap items-center gap-2.5">
            <h1 className="text-2xl font-bold text-slate-900 tracking-tight">Review & Download</h1>
            {activeProjectName && (
              <div className="flex items-center gap-1.5 text-xs text-slate-600">
                <span aria-hidden="true" className="text-slate-300">·</span>
                {renamingSnapshot ? (
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      value={snapshotNameDraft}
                      onChange={(e) => setSnapshotNameDraft(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') handleCommitSnapshotRename();
                        if (e.key === 'Escape') setRenamingSnapshot(false);
                      }}
                      className="h-7 px-2 text-xs font-medium text-slate-900 bg-white border border-blue-500 rounded-md focus:outline-none w-56"
                      autoFocus
                    />
                    <button
                      type="button"
                      disabled={savingSnapshotName}
                      onClick={handleCommitSnapshotRename}
                      className="h-7 px-2 text-xs font-medium bg-blue-700 hover:bg-blue-800 text-white rounded-md cursor-pointer"
                      title="Save name"
                    >
                      <Check className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => setRenamingSnapshot(false)}
                      className="h-7 w-7 flex items-center justify-center text-slate-500 hover:bg-slate-100 rounded-md cursor-pointer"
                      title="Cancel"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ) : (
                  <span className="inline-flex items-center gap-1 font-medium text-slate-800">
                    <span>{activeProjectName}</span>
                    {onRenameActiveProject && (
                      <button
                        type="button"
                        onClick={() => {
                          setSnapshotNameDraft(activeProjectName);
                          setRenamingSnapshot(true);
                        }}
                        className="p-1 text-slate-500 hover:text-blue-700 hover:bg-slate-100 rounded transition-colors cursor-pointer"
                        title="Rename saved project"
                        aria-label="Rename saved project"
                      >
                        <Pencil className="w-3 h-3" />
                      </button>
                    )}
                  </span>
                )}
              </div>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-1 tabular-nums">
            <span>Month {evaluationMonth}</span>
            <span aria-hidden="true">·</span>
            <span>
              {itemsList.length} selected job{itemsList.length === 1 ? '' : 's'}
            </span>
            <span aria-hidden="true">·</span>
            <span className="font-medium text-amber-800">{dataCounts.hasData} with data</span>
            {activeProjectSavedAt && (
              <>
                <span aria-hidden="true">·</span>
                <span>Saved {new Date(activeProjectSavedAt).toLocaleDateString()}</span>
              </>
            )}
            {lastDownloadedFile && (
              <>
                <span aria-hidden="true">·</span>
                <span className="text-emerald-700 font-medium">
                  Downloaded {lastDownloadedFile}
                </span>
              </>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {onOpenColumnsDrawer && hasSourceWorkbooks && (
            <button
              type="button"
              onClick={onOpenColumnsDrawer}
              className="h-10 px-3.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <SlidersHorizontal className="w-3.5 h-3.5 text-slate-500" />
              <span>Edit Columns</span>
            </button>
          )}

          {onOpenSaveModal && (
            <button
              type="button"
              id="step3-save-project-btn"
              disabled={itemsList.length === 0}
              onClick={onOpenSaveModal}
              className={`h-10 px-3.5 text-xs font-medium border rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap ${
                itemsList.length > 0
                  ? 'text-slate-800 bg-white hover:bg-slate-50 border-slate-300 cursor-pointer'
                  : 'text-slate-400 bg-slate-50 border-slate-200 cursor-not-allowed'
              }`}
            >
              <Save className="w-3.5 h-3.5 text-slate-600" />
              <span>Save Project</span>
            </button>
          )}

          <button
            type="button"
            id="download-excel-btn"
            disabled={!canDownload}
            onClick={handleDownload}
            className={`h-10 px-5 text-sm font-medium rounded-lg flex items-center justify-center gap-2 transition-colors whitespace-nowrap shrink-0 ${
              canDownload
                ? 'bg-blue-700 hover:bg-blue-800 text-white cursor-pointer'
                : 'bg-slate-200 text-slate-400 cursor-not-allowed'
            }`}
          >
            {isDownloading ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" />
                <span>Preparing Excel...</span>
              </>
            ) : (
              <>
                <Download className="w-4 h-4" />
                <span>Download Excel Statement</span>
              </>
            )}
          </button>
        </div>
      </div>

      {/* Contextual Notice if Excel 2 call rows exist but yielded 0 Inspection & 0 Others */}
      {showZeroExcel2Notice && (
        <div className="px-4 py-2.5 bg-amber-50 border border-amber-200 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs text-amber-900">
          <div className="flex items-center gap-2">
            <Calendar className="w-4 h-4 text-amber-700 shrink-0" />
            <span>
              {suggestedEvaluationMonth && suggestedEvaluationMonth !== evaluationMonth ? (
                <>
                  {excel2CallRowCount} Call Log row{excel2CallRowCount === 1 ? '' : 's'} found, dated in{' '}
                  <strong className="font-semibold">{formatMonthLabel(suggestedEvaluationMonth)}</strong> (current month is {formatMonthLabel(evaluationMonth)}).
                </>
              ) : (
                <>
                  {excel2CallRowCount} Call Log row{excel2CallRowCount === 1 ? '' : 's'} matched, but 0 hours fell in {formatMonthLabel(evaluationMonth)}. Check Call Log columns or click Details.
                </>
              )}
            </span>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {suggestedEvaluationMonth && suggestedEvaluationMonth !== evaluationMonth && onSwitchMonth && (
              <button
                type="button"
                onClick={() => onSwitchMonth(suggestedEvaluationMonth)}
                className="h-7 px-3 text-xs font-medium bg-amber-700 hover:bg-amber-800 text-white rounded-md transition-colors cursor-pointer whitespace-nowrap"
              >
                Switch to {formatMonthLabel(suggestedEvaluationMonth)}
              </button>
            )}
            {onOpenColumnsDrawer && hasSourceWorkbooks && (
              <button
                type="button"
                onClick={onOpenColumnsDrawer}
                className="h-7 px-2.5 text-xs font-medium text-amber-900 hover:bg-amber-100 rounded-md transition-colors cursor-pointer whitespace-nowrap"
              >
                Edit Columns
              </button>
            )}
          </div>
        </div>
      )}

      {/* Single-Elevation Summary Strip */}
      <div className="bg-white border border-slate-200 rounded-xl grid grid-cols-2 md:grid-cols-5 divide-y md:divide-y-0 md:divide-x divide-slate-200">
        <div className="px-5 py-3.5">
          <div className="text-xs text-slate-500">Selected Jobs</div>
          <div className="text-xl font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
            {itemsList.length}
          </div>
        </div>
        <div className="px-5 py-3.5">
          <div className="text-xs text-slate-500">Expediting</div>
          <div className="text-xl font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
            {fmt(totals.expediting)} <span className="text-xs font-normal text-slate-400">MH</span>
          </div>
        </div>
        <div className="px-5 py-3.5">
          <div className="text-xs text-slate-500">Inspection</div>
          <div className="text-xl font-mono font-semibold text-slate-900 mt-0.5 tabular-nums">
            {fmt(totals.inspection)} <span className="text-xs font-normal text-slate-400">MH</span>
          </div>
        </div>
        <div className="px-5 py-3.5">
          <div className="text-xs text-slate-500">Total Manhours</div>
          <div className="text-xl font-mono font-semibold text-blue-700 mt-0.5 tabular-nums">
            {fmt(totals.total)} <span className="text-xs font-normal text-slate-400">MH</span>
          </div>
        </div>
        <div className="px-5 py-3.5">
          <div className="text-xs text-slate-500">Net Shortfall</div>
          <div
            className={`text-xl font-mono font-semibold mt-0.5 tabular-nums ${
              !totals.hasAnyAssigned
                ? 'text-slate-400'
                : totals.shortfall < 0
                ? 'text-rose-700'
                : totals.shortfall === 0
                ? 'text-emerald-700'
                : 'text-amber-800'
            }`}
          >
            {totals.hasAnyAssigned ? (
              <>
                {fmt(totals.shortfall)} <span className="text-xs font-normal text-slate-400">WH</span>
              </>
            ) : (
              '—'
            )}
          </div>
        </div>
      </div>

      {/* Interactive Review Table with Frozen Column Headers & Totals Footer */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex flex-col md:flex-row md:items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative w-full sm:w-56">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Filter jobs..."
                className="w-full h-8 pl-9 pr-3 text-xs text-slate-800 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-blue-600"
              />
            </div>

            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
              {(
                [
                  { id: 'ALL', label: `All (${dataCounts.all})` },
                  { id: 'HAS_DATA', label: `Has Data (${dataCounts.hasData})` },
                  { id: 'EMPTY', label: `Empty (${dataCounts.empty})` },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setDataFilter(tab.id)}
                  className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap tabular-nums cursor-pointer ${
                    dataFilter === tab.id
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>
          </div>

          <span className="text-xs text-slate-500 hidden lg:inline whitespace-nowrap">
            Enter Assigned WH inline · Shortfall = Assigned WH − Total
          </span>
        </div>

        <div className="overflow-auto max-h-[calc(100vh-350px)] min-h-[320px]">
          {filteredItems.length === 0 ? (
            <div className="py-16 text-center text-sm text-slate-500 space-y-2">
              <p>
                {itemsList.length === 0
                  ? 'No selected jobs to display. Go back to select jobs.'
                  : 'No jobs match your current filter.'}
              </p>
              {itemsList.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setSearchQuery('');
                    setDataFilter('ALL');
                  }}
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
                  <th className={`${stickyThClass} py-2.5 pl-4 pr-3`}>Job No</th>
                  <th className={`${stickyThClass} py-2.5 px-3`}>FOI</th>
                  <th className={`${stickyThClass} py-2.5 px-2 text-right`}>RO</th>
                  <th className={`${stickyThClass} py-2.5 px-2 text-right`}>FD</th>
                  <th className={`${stickyThClass} py-2.5 px-2 text-right`}>OCS</th>
                  <th className={`${stickyThClass} py-2.5 px-2 text-right`}>Exp.</th>
                  <th className={`${stickyThClass} py-2.5 px-2 text-right`}>Inspn.</th>
                  <th className={`${stickyThClass} py-2.5 px-2 text-right`}>Others</th>
                  <th className={`${stickyThClass} py-2.5 px-2 text-right`}>Meeting</th>
                  <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>Total</th>
                  <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>
                    Assigned WH (Working hours)
                  </th>
                  <th className={`${stickyThClass} py-2.5 px-2.5 text-right`}>Shortfall</th>
                  <th className={`${stickyThClass} py-2.5 pl-2 pr-4 text-right`}>Actions</th>
                </tr>
              </thead>
              <tbody className="text-sm">
                {filteredItems.map((item) => {
                  const isEditing = editingJobNo === item.jobNumber && editDraft !== null;
                  const effectiveAssignedWh = getEffectiveAssignedWh(item);
                  const liveShortfall = computeShortfall(effectiveAssignedWh, item.total);
                  const hasData = hasReviewItemData({ ...item, assignedWh: effectiveAssignedWh });
                  const meetingPopulated = isPresentValue(item.meeting);
                  const assignedPopulated = effectiveAssignedWh !== null;
                  const assignedInputValue = Object.prototype.hasOwnProperty.call(
                    assignedDrafts,
                    item.jobNumber
                  )
                    ? assignedDrafts[item.jobNumber]
                    : item.assignedWh !== null && item.assignedWh !== undefined
                    ? String(item.assignedWh)
                    : '';

                  const rowBorderClass = hasData
                    ? 'border-b border-amber-200/80'
                    : 'border-b border-slate-200/70';

                  const editLiveTotal = isEditing
                    ? (parseFloat(editDraft.expediting) || 0) +
                      (parseFloat(editDraft.inspection) || 0) +
                      (parseFloat(editDraft.others) || 0) +
                      (parseFloat(editDraft.meeting) || 0)
                    : item.total;
                  const editLiveShortfall = isEditing
                    ? computeShortfall(parseOptionalAssignedWh(editDraft.assignedWh), editLiveTotal)
                    : liveShortfall;

                  return (
                    <tr
                      key={item.jobNumber}
                      className={`h-11 transition-colors ${
                        hasData
                          ? 'bg-amber-100/70 hover:bg-amber-100'
                          : 'bg-white hover:bg-slate-50'
                      }`}
                    >
                      <td
                        className={`pl-4 pr-3 font-mono whitespace-nowrap ${rowBorderClass} ${
                          hasData ? 'font-bold text-slate-950' : 'font-semibold text-slate-800'
                        }`}
                      >
                        {item.jobNumber}
                        {item.isOverridden && (
                          <span className="ml-1.5 text-[11px] font-sans font-medium text-amber-900">
                            Edited
                          </span>
                        )}
                      </td>
                      <td
                        className={`px-3 font-mono text-xs whitespace-nowrap ${rowBorderClass} ${
                          hasData && item.foiNumber ? 'text-slate-900 font-medium' : 'text-slate-600'
                        }`}
                      >
                        {item.foiNumber || '—'}
                      </td>

                      {isEditing ? (
                        <>
                          <td className="px-1.5 border-b border-slate-100">
                            <input
                              type="number"
                              step="any"
                              value={editDraft.runningOrders}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, runningOrders: e.target.value })
                              }
                              className="w-14 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-1.5 border-b border-slate-100">
                            <input
                              type="number"
                              step="any"
                              value={editDraft.fd}
                              onChange={(e) => setEditDraft({ ...editDraft, fd: e.target.value })}
                              className="w-14 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-1.5 border-b border-slate-100">
                            <input
                              type="number"
                              step="any"
                              value={editDraft.ocsDone}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, ocsDone: e.target.value })
                              }
                              className="w-14 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-1.5 border-b border-slate-100">
                            <input
                              type="number"
                              step="any"
                              value={editDraft.expediting}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, expediting: e.target.value })
                              }
                              className="w-16 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-1.5 border-b border-slate-100">
                            <input
                              type="number"
                              step="any"
                              value={editDraft.inspection}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, inspection: e.target.value })
                              }
                              className="w-16 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-1.5 border-b border-slate-100">
                            <input
                              type="number"
                              step="any"
                              value={editDraft.others}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, others: e.target.value })
                              }
                              className="w-16 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-1.5 border-b border-slate-100">
                            <input
                              type="number"
                              step="any"
                              value={editDraft.meeting}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, meeting: e.target.value })
                              }
                              className="w-16 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-2.5 text-right font-mono font-semibold text-blue-700 tabular-nums border-b border-slate-100">
                            {fmt(editLiveTotal)}
                          </td>
                          <td className="px-2 border-b border-slate-100 text-right">
                            <input
                              type="number"
                              min="0"
                              step="any"
                              placeholder="—"
                              value={editDraft.assignedWh}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, assignedWh: e.target.value })
                              }
                              className="w-20 h-7 px-1.5 text-right text-xs font-mono border border-blue-300 rounded bg-white tabular-nums"
                            />
                          </td>
                          <td className="px-2.5 text-right tabular-nums border-b border-slate-100">
                            {renderShortfallBadge(editLiveShortfall)}
                          </td>
                          <td className="pl-2 pr-4 border-b border-slate-100">
                            <div className="flex items-center justify-end gap-1">
                              <button
                                type="button"
                                disabled={savingRow}
                                onClick={() => saveEdit(item)}
                                className="h-7 px-2 bg-blue-700 hover:bg-blue-800 text-white rounded text-xs font-medium flex items-center gap-1 cursor-pointer"
                                title="Save"
                              >
                                <Check className="w-3.5 h-3.5" />
                                Save
                              </button>
                              <button
                                type="button"
                                onClick={cancelEdit}
                                className="h-7 w-7 flex items-center justify-center text-slate-500 hover:bg-slate-100 rounded cursor-pointer"
                                title="Cancel"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </td>
                        </>
                      ) : (
                        <>
                          <td className={`px-2 text-right tabular-nums ${rowBorderClass}`}>
                            <span className={getValueBadgeClass(item.runningOrders)}>
                              {formatDisplayValue(item.runningOrders)}
                            </span>
                          </td>
                          <td className={`px-2 text-right tabular-nums ${rowBorderClass}`}>
                            <span className={getValueBadgeClass(item.fd)}>
                              {formatDisplayValue(item.fd)}
                            </span>
                          </td>
                          <td className={`px-2 text-right tabular-nums ${rowBorderClass}`}>
                            <span className={getValueBadgeClass(item.ocsDone)}>
                              {formatDisplayValue(item.ocsDone)}
                            </span>
                          </td>
                          <td className={`px-2 text-right tabular-nums ${rowBorderClass}`}>
                            <span className={getValueBadgeClass(item.expediting)}>
                              {formatDisplayValue(item.expediting)}
                            </span>
                          </td>
                          <td className={`px-2 text-right tabular-nums ${rowBorderClass}`}>
                            <span className={getValueBadgeClass(item.inspection)}>
                              {formatDisplayValue(item.inspection)}
                            </span>
                          </td>
                          <td className={`px-2 text-right tabular-nums ${rowBorderClass}`}>
                            <span className={getValueBadgeClass(item.others)}>
                              {formatDisplayValue(item.others)}
                            </span>
                          </td>
                          <td className={`px-2 text-right ${rowBorderClass}`}>
                            <input
                              type="number"
                              min="0"
                              step="0.5"
                              defaultValue={item.meeting ?? 0}
                              key={`${item.jobNumber}-${item.meeting}`}
                              onBlur={(e) => handleMeetingBlur(item, e.target.value)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  (e.target as HTMLInputElement).blur();
                                }
                              }}
                              aria-label={`Meeting hours for ${item.jobNumber}`}
                              className={`w-16 h-7 px-2 text-right text-xs font-mono rounded tabular-nums focus:outline-none focus:bg-white focus:border-blue-600 focus:text-slate-950 transition-colors ${
                                meetingPopulated
                                  ? 'bg-amber-200/80 border border-amber-400 text-slate-950 font-bold shadow-2xs'
                                  : 'bg-white hover:bg-white border border-slate-300 text-slate-700'
                              }`}
                            />
                          </td>
                          <td className={`px-2.5 text-right tabular-nums ${rowBorderClass}`}>
                            <span className={getValueBadgeClass(item.total, true)}>
                              {formatDisplayValue(item.total)}
                            </span>
                          </td>
                          <td className={`px-2.5 text-right ${rowBorderClass}`}>
                            <input
                              type="number"
                              min="0"
                              step="0.5"
                              placeholder="—"
                              value={assignedInputValue}
                              onChange={(e) =>
                                setAssignedDrafts((prev) => ({
                                  ...prev,
                                  [item.jobNumber]: e.target.value,
                                }))
                              }
                              onBlur={(e) => handleAssignedWhCommit(item, e.target.value)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  (e.target as HTMLInputElement).blur();
                                }
                              }}
                              aria-label={`Assigned WH (Working hours) for ${item.jobNumber}`}
                              className={`w-20 h-7 px-2 text-right text-xs font-mono rounded tabular-nums focus:outline-none focus:bg-white focus:border-blue-600 focus:text-slate-950 transition-colors ${
                                assignedPopulated
                                  ? 'bg-blue-50/90 border border-blue-400 text-slate-950 font-bold shadow-2xs'
                                  : 'bg-white hover:bg-white border border-slate-300 text-slate-700 placeholder:text-slate-400'
                              }`}
                            />
                          </td>
                          <td className={`px-2.5 text-right tabular-nums ${rowBorderClass}`}>
                            {renderShortfallBadge(liveShortfall)}
                          </td>
                          <td className={`pl-2 pr-4 ${rowBorderClass}`}>
                            <div className="flex items-center justify-end gap-1">
                              <button
                                type="button"
                                onClick={() => setEvidenceJob(item)}
                                className={`h-7 px-2 text-xs font-medium rounded flex items-center gap-1 transition-colors cursor-pointer ${
                                  hasData
                                    ? 'text-slate-900 hover:text-blue-800 hover:bg-blue-50/90'
                                    : 'text-slate-700 hover:text-blue-700 hover:bg-blue-50/70'
                                }`}
                                title="View source details & formulas"
                              >
                                <Eye className="w-3.5 h-3.5" />
                                <span className="hidden xl:inline">Details</span>
                              </button>
                              <button
                                type="button"
                                onClick={() => startEdit(item)}
                                className={`h-7 w-7 flex items-center justify-center rounded transition-colors cursor-pointer ${
                                  hasData
                                    ? 'text-slate-800 hover:text-slate-950 hover:bg-amber-200/70'
                                    : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                                }`}
                                title="Edit values"
                                aria-label={`Edit ${item.jobNumber}`}
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => onDeleteItem(item.jobNumber)}
                                className="h-7 w-7 flex items-center justify-center text-slate-600 hover:text-rose-700 hover:bg-rose-50 rounded transition-colors cursor-pointer"
                                title="Remove job from export"
                                aria-label={`Remove ${item.jobNumber}`}
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </td>
                        </>
                      )}
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="h-10 text-xs font-semibold text-slate-900">
                  <td className={`${stickyTfootTdClass} pl-4 pr-3 whitespace-nowrap`} colSpan={2}>
                    {isFilteredView
                      ? `Showing ${filteredItems.length} of ${itemsList.length} · Grand Total`
                      : `Total (${itemsList.length} jobs)`}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2 text-right font-mono tabular-nums`}>
                    {fmt(totals.runningOrders)}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2 text-right font-mono tabular-nums`}>
                    {fmt(totals.fd)}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2 text-right font-mono tabular-nums`}>
                    {fmt(totals.ocsDone)}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2 text-right font-mono tabular-nums`}>
                    {fmt(totals.expediting)}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2 text-right font-mono tabular-nums`}>
                    {fmt(totals.inspection)}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2 text-right font-mono tabular-nums`}>
                    {fmt(totals.others)}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2 text-right font-mono tabular-nums`}>
                    {fmt(totals.meeting)}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2.5 text-right font-mono tabular-nums`}>
                    <span className={getValueBadgeClass(totals.total, true)}>
                      {fmt(totals.total)}
                    </span>
                  </td>
                  <td className={`${stickyTfootTdClass} px-2.5 text-right font-mono tabular-nums`}>
                    {totals.hasAnyAssigned ? (
                      <span className="inline-flex items-center justify-end min-w-[46px] px-2 py-0.5 rounded-md bg-blue-100 border border-blue-300 text-slate-950 font-bold font-mono text-xs">
                        {fmt(totals.assignedWh)}
                      </span>
                    ) : (
                      <span className="text-slate-400">—</span>
                    )}
                  </td>
                  <td className={`${stickyTfootTdClass} px-2.5 text-right font-mono tabular-nums`}>
                    {renderShortfallBadge(totals.hasAnyAssigned ? totals.shortfall : null)}
                  </td>
                  <td className={`${stickyTfootTdClass} pl-2 pr-4`} />
                </tr>
              </tfoot>
            </table>
          )}
        </div>
      </div>

      {/* Bottom Action Bar */}
      <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
        <button
          type="button"
          onClick={onBack}
          className="h-10 px-4 text-sm font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-2 transition-colors cursor-pointer"
        >
          <ArrowLeft className="w-4 h-4" />
          <span>{hasSourceWorkbooks ? 'Change Jobs' : 'Upload New Files'}</span>
        </button>

        <div className="flex items-center gap-2">
          {onOpenSaveModal && (
            <button
              type="button"
              disabled={itemsList.length === 0}
              onClick={onOpenSaveModal}
              className={`h-10 px-4 text-sm font-medium border rounded-lg flex items-center gap-2 transition-colors whitespace-nowrap ${
                itemsList.length > 0
                  ? 'text-slate-800 bg-white hover:bg-slate-50 border-slate-300 cursor-pointer'
                  : 'text-slate-400 bg-slate-50 border-slate-200 cursor-not-allowed'
              }`}
            >
              <Save className="w-4 h-4 text-slate-600" />
              <span>Save Project</span>
            </button>
          )}

          <button
            type="button"
            disabled={!canDownload}
            onClick={handleDownload}
            className={`h-10 px-5 text-sm font-medium rounded-lg flex items-center gap-2 transition-colors whitespace-nowrap ${
              canDownload
                ? 'bg-blue-700 hover:bg-blue-800 text-white cursor-pointer'
                : 'bg-slate-200 text-slate-400 cursor-not-allowed'
            }`}
          >
            {isDownloading ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" />
                <span>Preparing Excel...</span>
              </>
            ) : (
              <>
                <Download className="w-4 h-4" />
                <span>Download Excel Statement</span>
              </>
            )}
          </button>
        </div>
      </div>

      {/* Calculation Evidence & Lineage Modal */}
      <CalculationEvidenceModal
        job={evidenceJob}
        evaluationMonth={evaluationMonth}
        onClose={() => setEvidenceJob(null)}
      />
    </div>
  );
};
