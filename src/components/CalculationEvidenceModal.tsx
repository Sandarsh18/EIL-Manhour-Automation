import React, { useState, useEffect } from 'react';
import { X } from 'lucide-react';
import {
  JobCalculationResult,
  ReviewItem,
  CalculationLineageItem,
  Excel1OrderRecord,
  Excel2InspectionRecord,
} from '../types/eil.ts';
import {
  isPresentValue,
  formatDisplayValue,
  getValueBadgeClass,
} from '../utils/eilHighlight.ts';

export interface CalculationEvidenceModalProps {
  job: JobCalculationResult | ReviewItem | null;
  evaluationMonth?: string;
  initialTab?: 'summary' | 'excel1' | 'excel2' | 'lineage';
  onEditOverride?: (job: JobCalculationResult | ReviewItem) => void;
  onClose: () => void;
}

const STICKY_TH_CLASS =
  'sticky top-0 z-10 bg-slate-50 border-b border-slate-200 shadow-[0_1px_0_0_#e2e8f0] py-2 px-3 text-xs font-medium text-slate-600 whitespace-nowrap';

export const CalculationEvidenceModal: React.FC<CalculationEvidenceModalProps> = ({
  job,
  evaluationMonth = 'Current Cycle',
  initialTab = 'summary',
  onEditOverride,
  onClose,
}) => {
  const [activeTab, setActiveTab] = useState<'summary' | 'excel1' | 'excel2' | 'lineage'>(initialTab);
  const [excel1Filter, setExcel1Filter] = useState<'all' | 'running' | 'fd' | 'ocs' | 'excluded'>('all');
  const [excel2Filter, setExcel2Filter] = useState<'all' | 'inspection' | 'qap' | 'review' | 'conflict' | 'excluded'>('all');

  useEffect(() => {
    setActiveTab(initialTab);
    setExcel1Filter('all');
    setExcel2Filter('all');
  }, [job?.jobNumber, initialTab]);

  useEffect(() => {
    if (!job) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [job, onClose]);

  if (!job) return null;

  const jobNumber = job.jobNumber || 'Unknown Job';
  const foiNumber = job.foiNumber || '';
  const expediting = Number(job.expediting ?? 0);
  const inspection = Number(job.inspection ?? 0);
  const others = Number(job.others ?? 0);
  const meeting = Number(job.meeting ?? 0);
  const total = Number(job.total ?? 0);
  const fd = Number(job.fd ?? 0);
  const runningOrders = Number(job.runningOrders ?? 0);
  const ocsDone = Number(job.ocsDone ?? 0);

  const lineage: CalculationLineageItem[] = job.lineage || [];
  const sourceOrders: Excel1OrderRecord[] = job.sourceOrdersExcel1 || [];
  const sourceCalls: Excel2InspectionRecord[] = job.sourceCallsExcel2 || [];

  const isApproved = 'approvalStatus' in job && job.approvalStatus === 'APPROVED';
  const isOverridden = 'isOverridden' in job && job.isOverridden;
  const auditNotes = 'auditNotes' in job && typeof job.auditNotes === 'string' ? job.auditNotes.trim() : '';

  const statusText = isOverridden ? 'Edited' : isApproved ? 'Approved' : 'Calculated';

  // Derived breakdown metrics for accurate 1-line equations
  const inspectionCalls = sourceCalls.filter(
    (c) => c.status === 'INCLUDED_INSPECTION' || c.status === 'INCLUDED_INSPECTION_WITH_CONFLICT'
  );
  const qapCalls = sourceCalls.filter(
    (c) => c.status === 'INCLUDED_QAP' || c.status === 'INCLUDED_QAP_WITH_CONFLICT'
  );
  const reviewCalls = sourceCalls.filter((c) => c.status === 'INCLUDED_REVIEW');
  const conflictCalls = sourceCalls.filter(
    (c) => c.status.includes('CONFLICT') || c.status === 'AMBIGUOUS'
  );

  const inspectionDays = inspectionCalls.reduce((sum, c) => sum + (Number(c.numberOfDays) || 0), 0);
  const othersDays = [...qapCalls, ...reviewCalls].reduce(
    (sum, c) => sum + (Number(c.numberOfDays) || 0),
    0
  );

  const excel1EligibleCount = sourceOrders.filter((o) => o.eligibility === 'Eligible').length;
  const excel1ExcludedCount = sourceOrders.length - excel1EligibleCount;
  const excel2EligibleCount = sourceCalls.filter((c) => c.eligibility === 'Eligible').length;
  const excel2ExcludedCount = sourceCalls.length - excel2EligibleCount;

  const filteredOrders = sourceOrders.filter((ord) => {
    if (excel1Filter === 'all') return true;
    if (excel1Filter === 'running') return ord.classification === 'RUNNING_ORDER';
    if (excel1Filter === 'fd') return ord.classification === 'ORDERS_FD';
    if (excel1Filter === 'ocs') return ord.classification === 'OCS_DONE' || ord.classification === 'EXCLUDED_FD';
    if (excel1Filter === 'excluded') return ord.eligibility === 'Excluded' || ord.classification === 'INVALID';
    return true;
  });

  const filteredCalls = sourceCalls.filter((call) => {
    if (excel2Filter === 'all') return true;
    if (excel2Filter === 'inspection') {
      return call.status === 'INCLUDED_INSPECTION' || call.status === 'INCLUDED_INSPECTION_WITH_CONFLICT';
    }
    if (excel2Filter === 'qap') {
      return call.status === 'INCLUDED_QAP' || call.status === 'INCLUDED_QAP_WITH_CONFLICT';
    }
    if (excel2Filter === 'review') return call.status === 'INCLUDED_REVIEW';
    if (excel2Filter === 'conflict') return call.status.includes('CONFLICT') || call.status === 'AMBIGUOUS';
    if (excel2Filter === 'excluded') {
      return (
        call.eligibility === 'Excluded' ||
        call.status === 'EXCLUDED_DATES' ||
        call.status === 'ZERO_DAYS' ||
        call.status === 'NO_ACTIVITY' ||
        call.status === 'NO_DATES'
      );
    }
    return true;
  });

  const tabs = [
    { id: 'summary' as const, label: 'Summary' },
    { id: 'excel1' as const, label: `Orders (${sourceOrders.length})` },
    { id: 'excel2' as const, label: `Calls (${sourceCalls.length})` },
    { id: 'lineage' as const, label: `Cell Trace (${lineage.length})` },
  ];

  return (
    <div
      id="calculation-evidence-modal-backdrop"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 backdrop-blur-xs p-3 sm:p-5"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-labelledby="evidence-modal-title"
    >
      <div
        id="calculation-evidence-modal-container"
        className="relative w-full max-w-5xl max-h-[88vh] flex flex-col bg-white rounded-xl shadow-2xl border border-slate-200 overflow-hidden text-slate-800"
      >
        {/* Compact Header */}
        <div
          id="evidence-modal-header"
          className="flex items-center justify-between gap-4 px-5 py-3.5 border-b border-slate-200 bg-white shrink-0"
        >
          <div className="flex flex-wrap items-baseline gap-x-2.5 gap-y-0.5 min-w-0">
            <h2
              id="evidence-modal-title"
              className="text-base font-bold text-slate-900 tracking-tight font-mono whitespace-nowrap"
            >
              Job {jobNumber}
            </h2>
            <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500 tabular-nums">
              <span>{evaluationMonth}</span>
              <span aria-hidden="true">·</span>
              <span
                className={
                  isOverridden
                    ? 'text-amber-700 font-medium'
                    : isApproved
                    ? 'text-emerald-700 font-medium'
                    : 'text-slate-600'
                }
              >
                {statusText}
              </span>
              {foiNumber && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="font-mono text-slate-600">FOI {foiNumber}</span>
                </>
              )}
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {onEditOverride && (
              <button
                type="button"
                id="modal-edit-override-btn"
                onClick={() => onEditOverride(job)}
                className="h-8 px-3 text-xs font-medium text-blue-700 bg-blue-50 hover:bg-blue-100 rounded-lg transition-colors whitespace-nowrap cursor-pointer"
              >
                Edit
              </button>
            )}
            <button
              type="button"
              id="close-evidence-modal-btn"
              onClick={onClose}
              className="h-8 w-8 flex items-center justify-center rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition-colors cursor-pointer"
              title="Close (Esc)"
              aria-label="Close Job Details"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Slim Divided 5-Metric Strip (no nested cards) */}
        <div
          id="evidence-modal-summary-strip"
          className="grid grid-cols-2 sm:grid-cols-5 divide-y sm:divide-y-0 sm:divide-x divide-slate-200 border-b border-slate-200 bg-slate-50/70 shrink-0"
        >
          <div className="px-4 py-2.5 flex items-center justify-between sm:block">
            <div className="text-[11px] font-medium text-slate-500">Expediting</div>
            <div className="sm:mt-1 tabular-nums">
              <span className={getValueBadgeClass(expediting)}>
                {formatDisplayValue(expediting)} MH
              </span>
            </div>
          </div>

          <div className="px-4 py-2.5 flex items-center justify-between sm:block">
            <div className="text-[11px] font-medium text-slate-500">Inspection</div>
            <div className="sm:mt-1 tabular-nums">
              <span className={getValueBadgeClass(inspection)}>
                {formatDisplayValue(inspection)} MH
              </span>
            </div>
          </div>

          <div className="px-4 py-2.5 flex items-center justify-between sm:block">
            <div className="text-[11px] font-medium text-slate-500">Others</div>
            <div className="sm:mt-1 tabular-nums">
              <span className={getValueBadgeClass(others)}>
                {formatDisplayValue(others)} MH
              </span>
            </div>
          </div>

          <div className="px-4 py-2.5 flex items-center justify-between sm:block">
            <div className="text-[11px] font-medium text-slate-500">Meeting</div>
            <div className="sm:mt-1 tabular-nums">
              <span className={getValueBadgeClass(meeting)}>
                {formatDisplayValue(meeting)} MH
              </span>
            </div>
          </div>

          <div className="px-4 py-2.5 flex items-center justify-between sm:block col-span-2 sm:col-span-1 bg-white/60">
            <div className="text-[11px] font-semibold text-slate-700">Total</div>
            <div className="sm:mt-1 tabular-nums">
              <span className={getValueBadgeClass(total, true)}>
                {formatDisplayValue(total)} MH
              </span>
            </div>
          </div>
        </div>

        {/* Clean 4-Tab Bar */}
        <div
          id="evidence-modal-nav-tabs"
          className="flex items-center gap-5 px-5 border-b border-slate-200 bg-white shrink-0 overflow-x-auto"
        >
          {tabs.map((tab) => {
            const isActive = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                id={`tab-btn-${tab.id}`}
                onClick={() => setActiveTab(tab.id)}
                className={`py-2.5 text-xs font-medium border-b-2 transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                  isActive
                    ? 'border-blue-700 text-slate-900'
                    : 'border-transparent text-slate-500 hover:text-slate-800'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </div>

        {/* Modal Body */}
        <div
          id="evidence-modal-content-area"
          className="flex-1 overflow-y-auto p-5 bg-white"
        >
          {/* TAB 1: COMPACT SUMMARY BREAKDOWN TABLE */}
          {activeTab === 'summary' && (
            <div className="space-y-3">
              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-separate border-spacing-0">
                    <thead>
                      <tr>
                        <th className={`${STICKY_TH_CLASS} pl-4`}>Category</th>
                        <th className={STICKY_TH_CLASS}>Inputs</th>
                        <th className={STICKY_TH_CLASS}>Formula</th>
                        <th className={`${STICKY_TH_CLASS} pr-4 text-right`}>Manhours</th>
                      </tr>
                    </thead>
                    <tbody className="text-xs [&_td]:border-b [&_td]:border-slate-100">
                      <tr className={isPresentValue(expediting) ? 'bg-amber-50/40' : 'bg-white'}>
                        <td className="py-2.5 pl-4 pr-3 font-semibold text-slate-900 whitespace-nowrap">
                          Expediting
                        </td>
                        <td className="py-2.5 px-3 text-slate-600 font-mono tabular-nums whitespace-nowrap">
                          RO {runningOrders} · OCS {ocsDone} · FD {fd}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums whitespace-nowrap">
                          2 × ({runningOrders} + {ocsDone})
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-right tabular-nums whitespace-nowrap">
                          <span className={getValueBadgeClass(expediting)}>
                            {formatDisplayValue(expediting)} MH
                          </span>
                        </td>
                      </tr>

                      <tr className={isPresentValue(inspection) ? 'bg-amber-50/40' : 'bg-white'}>
                        <td className="py-2.5 pl-4 pr-3 font-semibold text-slate-900 whitespace-nowrap">
                          Inspection
                        </td>
                        <td className="py-2.5 px-3 text-slate-600 font-mono tabular-nums whitespace-nowrap">
                          {inspectionCalls.length} active call{inspectionCalls.length === 1 ? '' : 's'}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums whitespace-nowrap">
                          {formatDisplayValue(inspectionDays)} days × 8
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-right tabular-nums whitespace-nowrap">
                          <span className={getValueBadgeClass(inspection)}>
                            {formatDisplayValue(inspection)} MH
                          </span>
                        </td>
                      </tr>

                      <tr className={isPresentValue(others) ? 'bg-amber-50/40' : 'bg-white'}>
                        <td className="py-2.5 pl-4 pr-3 font-semibold text-slate-900 whitespace-nowrap">
                          Others (QAP / Review)
                        </td>
                        <td className="py-2.5 px-3 text-slate-600 font-mono tabular-nums whitespace-nowrap">
                          {qapCalls.length} QAP · {reviewCalls.length} Review
                          {conflictCalls.length > 0 ? ` · ${conflictCalls.length} conflict` : ''}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700 tabular-nums whitespace-nowrap">
                          {formatDisplayValue(othersDays)} days × 1
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-right tabular-nums whitespace-nowrap">
                          <span className={getValueBadgeClass(others)}>
                            {formatDisplayValue(others)} MH
                          </span>
                        </td>
                      </tr>

                      <tr className={isPresentValue(meeting) ? 'bg-amber-50/40' : 'bg-white'}>
                        <td className="py-2.5 pl-4 pr-3 font-semibold text-slate-900 whitespace-nowrap">
                          Meeting
                        </td>
                        <td className="py-2.5 px-3 text-slate-500 whitespace-nowrap">
                          Direct hours
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-400 whitespace-nowrap">
                          —
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-right tabular-nums whitespace-nowrap">
                          <span className={getValueBadgeClass(meeting)}>
                            {formatDisplayValue(meeting)} MH
                          </span>
                        </td>
                      </tr>
                    </tbody>
                    <tfoot className="bg-slate-50 text-xs">
                      <tr>
                        <td className="py-2.5 pl-4 pr-3 font-semibold text-slate-900 border-t border-slate-200 whitespace-nowrap">
                          Total
                        </td>
                        <td className="py-2.5 px-3 text-slate-500 border-t border-slate-200 whitespace-nowrap">
                          Sum of categories
                        </td>
                        <td className="py-2.5 px-3 font-mono text-slate-700 border-t border-slate-200 tabular-nums whitespace-nowrap">
                          {formatDisplayValue(expediting)} + {formatDisplayValue(inspection)} +{' '}
                          {formatDisplayValue(others)} + {formatDisplayValue(meeting)}
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-right border-t border-slate-200 tabular-nums whitespace-nowrap">
                          <span className={getValueBadgeClass(total, true)}>
                            {formatDisplayValue(total)} MH
                          </span>
                        </td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </div>

              {/* Compact Inline Source Links */}
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500 px-0.5 tabular-nums">
                <div className="flex flex-wrap items-center gap-2">
                  <span>Sources:</span>
                  <button
                    type="button"
                    onClick={() => setActiveTab('excel1')}
                    className="text-slate-700 hover:text-blue-700 font-medium underline-offset-2 hover:underline cursor-pointer"
                  >
                    Excel 1 ({sourceOrders.length} order{sourceOrders.length === 1 ? '' : 's'})
                  </button>
                  <span aria-hidden="true">·</span>
                  <button
                    type="button"
                    onClick={() => setActiveTab('excel2')}
                    className="text-slate-700 hover:text-blue-700 font-medium underline-offset-2 hover:underline cursor-pointer"
                  >
                    Excel 2 ({sourceCalls.length} call{sourceCalls.length === 1 ? '' : 's'})
                  </button>
                  <span aria-hidden="true">·</span>
                  <button
                    type="button"
                    onClick={() => setActiveTab('lineage')}
                    className="text-slate-700 hover:text-blue-700 font-medium underline-offset-2 hover:underline cursor-pointer"
                  >
                    Cell Trace ({lineage.length})
                  </button>
                </div>

                {auditNotes && (
                  <span className="text-slate-600 truncate max-w-md" title={auditNotes}>
                    Note: {auditNotes}
                  </span>
                )}
              </div>
            </div>
          )}

          {/* TAB 2: EXCEL 1 ORDERS */}
          {activeTab === 'excel1' && (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
                  {(
                    [
                      { id: 'all', label: `All (${sourceOrders.length})` },
                      { id: 'running', label: `Running (${runningOrders})` },
                      { id: 'ocs', label: `OCS (${ocsDone})` },
                      { id: 'fd', label: `FD (${fd})` },
                      ...(excel1ExcludedCount > 0
                        ? [{ id: 'excluded' as const, label: `Excluded (${excel1ExcludedCount})` }]
                        : []),
                    ] as const
                  ).map((btn) => (
                    <button
                      key={btn.id}
                      type="button"
                      onClick={() => setExcel1Filter(btn.id)}
                      className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap tabular-nums cursor-pointer ${
                        excel1Filter === btn.id
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {btn.label}
                    </button>
                  ))}
                </div>

                <div className="text-xs text-slate-500 tabular-nums">
                  Eligible <span className="font-semibold text-slate-800">{excel1EligibleCount}</span>
                  <span className="mx-1.5" aria-hidden="true">·</span>
                  Excluded <span className="font-semibold text-slate-800">{excel1ExcludedCount}</span>
                </div>
              </div>

              {filteredOrders.length === 0 ? (
                <div className="py-12 text-center border border-slate-200 rounded-xl text-slate-500 text-xs">
                  No order records match this filter.
                </div>
              ) : (
                <div className="border border-slate-200 rounded-xl overflow-hidden">
                  <div className="overflow-auto max-h-[420px]">
                    <table className="w-full text-left text-xs border-separate border-spacing-0">
                      <thead>
                        <tr>
                          <th className={STICKY_TH_CLASS}>#</th>
                          <th className={STICKY_TH_CLASS}>FOI</th>
                          <th className={STICKY_TH_CLASS}>PO Number</th>
                          <th className={STICKY_TH_CLASS}>Description</th>
                          <th className={`${STICKY_TH_CLASS} text-right`}>Balance Qty</th>
                          <th className={STICKY_TH_CLASS}>OCS Date</th>
                          <th className={STICKY_TH_CLASS}>Head RPO</th>
                          <th className={STICKY_TH_CLASS}>Classification</th>
                          <th className={STICKY_TH_CLASS}>Eligibility</th>
                          <th className={STICKY_TH_CLASS}>Source Cell</th>
                        </tr>
                      </thead>
                      <tbody className="[&_td]:border-b [&_td]:border-slate-100">
                        {filteredOrders.map((ord, idx) => {
                          const isPopBal = isPresentValue(ord.balanceQty);
                          return (
                            <tr
                              key={`ord-${ord.rowIndex || idx}`}
                              className={`transition-colors ${
                                isPopBal
                                  ? 'bg-amber-50/40 hover:bg-amber-100/40'
                                  : 'bg-white hover:bg-slate-50'
                              }`}
                            >
                              <td className="py-2 px-3 font-mono text-slate-400 tabular-nums">{idx + 1}</td>
                              <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                                {ord.foiNumber || <span className="text-slate-400">—</span>}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-800 whitespace-nowrap">
                                {ord.poNumber || ord.orderNo || '—'}
                              </td>
                              <td className="py-2 px-3 text-slate-700 max-w-[200px] truncate" title={ord.description}>
                                {ord.description || '—'}
                              </td>
                              <td className="py-2 px-3 text-right tabular-nums">
                                <span className={getValueBadgeClass(ord.balanceQty)}>
                                  {formatDisplayValue(ord.balanceQty, '0')}
                                </span>
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-600 whitespace-nowrap">
                                {ord.ocsDate || '—'}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-600 whitespace-nowrap">
                                {ord.headRpoDate || <span className="text-slate-400">—</span>}
                              </td>
                              <td className="py-2 px-3 font-medium whitespace-nowrap">
                                <span
                                  className={
                                    ord.classification === 'RUNNING_ORDER'
                                      ? 'text-amber-800'
                                      : ord.classification === 'ORDERS_FD'
                                      ? 'text-emerald-700'
                                      : ord.classification === 'OCS_DONE'
                                      ? 'text-blue-700'
                                      : 'text-slate-500'
                                  }
                                >
                                  {ord.classificationLabel}
                                </span>
                              </td>
                              <td className="py-2 px-3 whitespace-nowrap">
                                <span
                                  className={
                                    ord.eligibility === 'Eligible'
                                      ? 'text-emerald-700 font-medium'
                                      : 'text-rose-700 font-medium'
                                  }
                                >
                                  {ord.eligibility}
                                </span>
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-500 whitespace-nowrap">
                                {ord.sourceCell || `Row ${ord.rowIndex}`}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* TAB 3: EXCEL 2 CALLS */}
          {activeTab === 'excel2' && (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
                  {(
                    [
                      { id: 'all', label: `All (${sourceCalls.length})` },
                      { id: 'inspection', label: `Inspection (${inspectionCalls.length})` },
                      { id: 'qap', label: `QAP (${qapCalls.length})` },
                      { id: 'review', label: `Review (${reviewCalls.length})` },
                      ...(conflictCalls.length > 0
                        ? [{ id: 'conflict' as const, label: `Conflicts (${conflictCalls.length})` }]
                        : []),
                      ...(excel2ExcludedCount > 0
                        ? [{ id: 'excluded' as const, label: `Excluded (${excel2ExcludedCount})` }]
                        : []),
                    ] as const
                  ).map((btn) => (
                    <button
                      key={btn.id}
                      type="button"
                      onClick={() => setExcel2Filter(btn.id)}
                      className={`px-2.5 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap tabular-nums cursor-pointer ${
                        excel2Filter === btn.id
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {btn.label}
                    </button>
                  ))}
                </div>

                <div className="text-xs text-slate-500 tabular-nums">
                  Eligible <span className="font-semibold text-slate-800">{excel2EligibleCount}</span>
                  <span className="mx-1.5" aria-hidden="true">·</span>
                  Excluded <span className="font-semibold text-slate-800">{excel2ExcludedCount}</span>
                </div>
              </div>

              {filteredCalls.length === 0 ? (
                <div className="py-12 text-center border border-slate-200 rounded-xl text-slate-500 text-xs">
                  No call records match this filter.
                </div>
              ) : (
                <div className="border border-slate-200 rounded-xl overflow-hidden">
                  <div className="overflow-auto max-h-[420px]">
                    <table className="w-full text-left text-xs border-separate border-spacing-0">
                      <thead>
                        <tr>
                          <th className={STICKY_TH_CLASS}>Call #</th>
                          <th className={STICKY_TH_CLASS}>FOI</th>
                          <th className={STICKY_TH_CLASS}>Contractor</th>
                          <th className={STICKY_TH_CLASS}>Vendor</th>
                          <th className={STICKY_TH_CLASS}>Item</th>
                          <th className={STICKY_TH_CLASS}>Inspection Dates</th>
                          <th className={STICKY_TH_CLASS}>Review Dates</th>
                          <th className={STICKY_TH_CLASS}>QAP</th>
                          <th className={`${STICKY_TH_CLASS} text-right`}>Days</th>
                          <th className={`${STICKY_TH_CLASS} text-center`}>Mult.</th>
                          <th className={`${STICKY_TH_CLASS} text-right`}>MH</th>
                          <th className={STICKY_TH_CLASS}>Status / Reason</th>
                          <th className={STICKY_TH_CLASS}>Source Cell</th>
                        </tr>
                      </thead>
                      <tbody className="[&_td]:border-b [&_td]:border-slate-100">
                        {filteredCalls.map((call, idx) => {
                          const hasMh = isPresentValue(call.computedMh);
                          return (
                            <tr
                              key={`call-${call.rowIndex || idx}`}
                              className={`transition-colors ${
                                hasMh
                                  ? 'bg-amber-50/40 hover:bg-amber-100/40'
                                  : 'bg-white hover:bg-slate-50'
                              }`}
                            >
                              <td className="py-2 px-3 font-mono font-medium text-slate-900 whitespace-nowrap">
                                {call.callNo || `Row ${call.rowIndex}`}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                                {call.foiNumber || <span className="text-slate-400">—</span>}
                              </td>
                              <td
                                className="py-2 px-3 text-slate-700 max-w-[140px] truncate"
                                title={call.contractor || 'Not Available'}
                              >
                                {call.contractor || <span className="text-slate-400">—</span>}
                              </td>
                              <td
                                className="py-2 px-3 text-slate-700 max-w-[140px] truncate"
                                title={call.vendor || 'Not Available'}
                              >
                                {call.vendor || <span className="text-slate-400">—</span>}
                              </td>
                              <td
                                className="py-2 px-3 text-slate-600 max-w-[140px] truncate"
                                title={call.itemDescription || 'Not Available'}
                              >
                                {call.itemDescription || <span className="text-slate-400">—</span>}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                                {call.inspectionFrom || call.inspectionUpto
                                  ? `${call.inspectionFrom || '—'} → ${call.inspectionUpto || '—'}`
                                  : '—'}
                              </td>
                              <td
                                className="py-2 px-3 font-mono text-slate-700 max-w-[110px] truncate"
                                title={call.reviewDates || '—'}
                              >
                                {call.reviewDates || '—'}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-700 whitespace-nowrap">
                                {call.qapApproval || '—'}
                              </td>
                              <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-800">
                                {call.numberOfDays}
                              </td>
                              <td className="py-2 px-3 text-center font-mono text-slate-500">
                                {call.multiplier}
                              </td>
                              <td className="py-2 px-3 text-right tabular-nums">
                                <span className={getValueBadgeClass(call.computedMh)}>
                                  {formatDisplayValue(call.computedMh)}
                                </span>
                              </td>
                              <td className="py-2 px-3 text-[11px] max-w-[200px]">
                                <span
                                  className={
                                    call.status === 'INCLUDED_INSPECTION'
                                      ? 'text-emerald-700 font-medium'
                                      : call.status.includes('CONFLICT')
                                      ? 'text-amber-800 font-medium'
                                      : call.status === 'INCLUDED_QAP' || call.status === 'INCLUDED_REVIEW'
                                      ? 'text-blue-700 font-medium'
                                      : 'text-slate-500'
                                  }
                                  title={call.reason}
                                >
                                  {call.reason || 'Excluded'}
                                </span>
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-500 whitespace-nowrap">
                                {call.sourceCell || `Row ${call.rowIndex}`}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* TAB 4: CELL TRACE */}
          {activeTab === 'lineage' && (
            <div>
              {lineage.length === 0 ? (
                <div className="py-12 text-center border border-slate-200 rounded-xl text-slate-500 text-xs">
                  No cell trace entries recorded for this job.
                </div>
              ) : (
                <div className="border border-slate-200 rounded-xl overflow-hidden">
                  <div className="overflow-auto max-h-[420px]">
                    <table className="w-full text-left text-xs border-separate border-spacing-0">
                      <thead>
                        <tr>
                          <th className={STICKY_TH_CLASS}>Field</th>
                          <th className={STICKY_TH_CLASS}>Workbook</th>
                          <th className={STICKY_TH_CLASS}>Sheet</th>
                          <th className={STICKY_TH_CLASS}>Row / Cell</th>
                          <th className={STICKY_TH_CLASS}>Column</th>
                          <th className={STICKY_TH_CLASS}>Rule</th>
                          <th className={STICKY_TH_CLASS}>Calculation</th>
                          <th className={`${STICKY_TH_CLASS} text-right`}>Result</th>
                        </tr>
                      </thead>
                      <tbody className="[&_td]:border-b [&_td]:border-slate-100">
                        {lineage.map((item, idx) => {
                          const populated = isPresentValue(item.calculatedValue);
                          return (
                            <tr
                              key={`lin-${idx}`}
                              className={`transition-colors ${
                                populated
                                  ? 'bg-amber-50/40 hover:bg-amber-100/40'
                                  : 'bg-white hover:bg-slate-50'
                              }`}
                            >
                              <td className="py-2 px-3 font-semibold text-slate-900 whitespace-nowrap">
                                {item.field}
                              </td>
                              <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                                {item.sourceWorkbook}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-600 whitespace-nowrap">
                                {item.sourceSheet}
                              </td>
                              <td className="py-2 px-3 font-mono text-blue-700 whitespace-nowrap">
                                {item.sourceCell || (item.sourceRow ? `Row ${item.sourceRow}` : 'Formula')}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-600 whitespace-nowrap">
                                {item.column || '—'}
                              </td>
                              <td className="py-2 px-3 text-slate-700 max-w-[200px]">
                                {item.ruleApplied}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-600 max-w-[220px]">
                                {item.intermediateCalculation || '—'}
                              </td>
                              <td className="py-2 px-3 text-right tabular-nums">
                                <span className={getValueBadgeClass(item.calculatedValue)}>
                                  {formatDisplayValue(item.calculatedValue)}
                                </span>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}
        </div>

        {/* Compact Footer */}
        <div
          id="evidence-modal-footer"
          className="flex items-center justify-between px-5 py-3 border-t border-slate-200 bg-slate-50 shrink-0"
        >
          <div className="text-xs text-slate-500 tabular-nums">
            Total: <strong className="font-mono text-slate-900">{formatDisplayValue(total)} MH</strong>
          </div>
          <button
            type="button"
            id="evidence-modal-bottom-close-btn"
            onClick={onClose}
            className="h-8 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-100 transition-colors cursor-pointer"
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
};
