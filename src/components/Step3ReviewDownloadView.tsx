import React, { useState, useMemo } from 'react';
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
  onUpdateItem: (jobNumber: string, updates: Partial<ReviewItem>) => Promise<void>;
  onDeleteItem: (jobNumber: string) => Promise<void>;
  onDownloadExcel: () => Promise<string | null>;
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

export const Step3ReviewDownloadView: React.FC<Step3ReviewDownloadViewProps> = ({
  reviewItems,
  evaluationMonth,
  suggestedEvaluationMonth = null,
  onUpdateItem,
  onDeleteItem,
  onDownloadExcel,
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
    auditNotes: string;
  } | null>(null);
  const [savingRow, setSavingRow] = useState(false);
  const [lastDownloadedFile, setLastDownloadedFile] = useState<string | null>(null);

  const itemsList = useMemo(() => {
    return (Object.values(reviewItems || {}) as ReviewItem[])
      .filter(
        (item): item is ReviewItem =>
          Boolean(item && typeof item === 'object' && typeof item.jobNumber === 'string' && item.jobNumber.trim().length > 0)
      )
      .sort((a, b) => (a.jobNumber || '').localeCompare(b.jobNumber || ''));
  }, [reviewItems]);

  const dataCounts = useMemo(() => {
    let hasData = 0;
    for (const item of itemsList) {
      if (hasReviewItemData(item)) hasData++;
    }
    return {
      all: itemsList.length,
      hasData,
      empty: itemsList.length - hasData,
    };
  }, [itemsList]);

  const filteredItems = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return itemsList.filter((item) => {
      const populated = hasReviewItemData(item);
      if (dataFilter === 'HAS_DATA' && !populated) return false;
      if (dataFilter === 'EMPTY' && populated) return false;

      if (q) {
        const matchJob = item.jobNumber.toLowerCase().includes(q);
        const matchFoi = (item.foiNumber || '').toLowerCase().includes(q);
        if (!matchJob && !matchFoi) return false;
      }
      return true;
    });
  }, [itemsList, searchQuery, dataFilter]);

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
      }
    );
  }, [itemsList]);

  const fmt = (n: number) => {
    const rounded = Math.round((Number(n) || 0) * 100) / 100;
    return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(2).replace(/0$/, '');
  };

  const startEdit = (item: ReviewItem) => {
    setEditingJobNo(item.jobNumber);
    setEditDraft({
      runningOrders: String(item.runningOrders ?? 0),
      fd: String(item.fd ?? 0),
      ocsDone: String(item.ocsDone ?? 0),
      expediting: String(item.expediting ?? 0),
      inspection: String(item.inspection ?? 0),
      others: String(item.others ?? 0),
      meeting: String(item.meeting ?? 0),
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

      await onUpdateItem(item.jobNumber, {
        runningOrders,
        fd,
        ocsDone,
        expediting,
        inspection,
        others,
        meeting,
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

  const handleDownload = async () => {
    const fileName = await onDownloadExcel();
    if (fileName) {
      setLastDownloadedFile(fileName);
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
    <div className="max-w-6xl mx-auto space-y-5">
      {/* Header Row */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-3">
        <div>
          <h1 className="text-2xl font-bold text-slate-900 tracking-tight">Review & Download</h1>
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-1 tabular-nums">
            <span>Month {evaluationMonth}</span>
            <span aria-hidden="true">·</span>
            <span>
              {itemsList.length} selected job{itemsList.length === 1 ? '' : 's'}
            </span>
            <span aria-hidden="true">·</span>
            <span className="font-medium text-amber-800">{dataCounts.hasData} with data</span>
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

        <div className="flex items-center gap-2 shrink-0">
          {onOpenColumnsDrawer && (
            <button
              type="button"
              onClick={onOpenColumnsDrawer}
              className="h-10 px-3.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <SlidersHorizontal className="w-3.5 h-3.5 text-slate-500" />
              <span>Edit Columns</span>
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
            {onOpenColumnsDrawer && (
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

      {/* Single-Elevation 4-Metric Summary Strip */}
      <div className="bg-white border border-slate-200 rounded-xl grid grid-cols-2 md:grid-cols-4 divide-y md:divide-y-0 md:divide-x divide-slate-200">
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

          <span className="text-xs text-slate-400 hidden lg:inline whitespace-nowrap">
            Highlighted rows & cells hold non-zero values · Edit Meeting inline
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
                  <th className={`${stickyThClass} py-2.5 px-3 text-right`}>Total</th>
                  <th className={`${stickyThClass} py-2.5 pl-2 pr-4 text-right`}>Actions</th>
                </tr>
              </thead>
              <tbody className="text-sm">
                {filteredItems.map((item) => {
                  const isEditing = editingJobNo === item.jobNumber && editDraft !== null;
                  const hasData = hasReviewItemData(item);
                  const meetingPopulated = isPresentValue(item.meeting);

                  const rowBorderClass = hasData
                    ? 'border-b border-amber-200/80'
                    : 'border-b border-slate-200/70';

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
                          <td className="px-3 text-right font-mono font-semibold text-blue-700 tabular-nums border-b border-slate-100">
                            {fmt(
                              (parseFloat(editDraft.expediting) || 0) +
                                (parseFloat(editDraft.inspection) || 0) +
                                (parseFloat(editDraft.others) || 0) +
                                (parseFloat(editDraft.meeting) || 0)
                            )}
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
                          <td className="px-2 text-right tabular-nums border-b border-slate-100">
                            <span className={getValueBadgeClass(item.runningOrders)}>
                              {formatDisplayValue(item.runningOrders)}
                            </span>
                          </td>
                          <td className="px-2 text-right tabular-nums border-b border-slate-100">
                            <span className={getValueBadgeClass(item.fd)}>
                              {formatDisplayValue(item.fd)}
                            </span>
                          </td>
                          <td className="px-2 text-right tabular-nums border-b border-slate-100">
                            <span className={getValueBadgeClass(item.ocsDone)}>
                              {formatDisplayValue(item.ocsDone)}
                            </span>
                          </td>
                          <td className="px-2 text-right tabular-nums border-b border-slate-100">
                            <span className={getValueBadgeClass(item.expediting)}>
                              {formatDisplayValue(item.expediting)}
                            </span>
                          </td>
                          <td className="px-2 text-right tabular-nums border-b border-slate-100">
                            <span className={getValueBadgeClass(item.inspection)}>
                              {formatDisplayValue(item.inspection)}
                            </span>
                          </td>
                          <td className="px-2 text-right tabular-nums border-b border-slate-100">
                            <span className={getValueBadgeClass(item.others)}>
                              {formatDisplayValue(item.others)}
                            </span>
                          </td>
                          <td className="px-2 text-right border-b border-slate-100">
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
                          <td className="px-3 text-right tabular-nums border-b border-slate-200/70">
                            <span className={getValueBadgeClass(item.total, true)}>
                              {formatDisplayValue(item.total)}
                            </span>
                          </td>
                          <td className="pl-2 pr-4 border-b border-slate-200/70">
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
                                <span className="hidden lg:inline">Details</span>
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
                  <td className={`${stickyTfootTdClass} px-3 text-right font-mono tabular-nums`}>
                    <span className={getValueBadgeClass(totals.total, true)}>
                      {fmt(totals.total)}
                    </span>
                  </td>
                  <td className={`${stickyTfootTdClass} pl-2 pr-4`} />
                </tr>
              </tfoot>
            </table>
          )}
        </div>
      </div>

      {/* Bottom Action Bar */}
      <div className="flex items-center justify-between gap-3 pt-1">
        <button
          type="button"
          onClick={onBack}
          className="h-10 px-4 text-sm font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-2 transition-colors cursor-pointer"
        >
          <ArrowLeft className="w-4 h-4" />
          <span>Change Jobs</span>
        </button>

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

      {/* Calculation Evidence & Lineage Modal */}
      <CalculationEvidenceModal
        job={evidenceJob}
        evaluationMonth={evaluationMonth}
        onClose={() => setEvidenceJob(null)}
      />
    </div>
  );
};
