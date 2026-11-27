import React, { useState, useEffect } from 'react';
import { X, Save, FolderOpen, Trash2, Check, AlertCircle, Pencil, BarChart3 } from 'lucide-react';
import { SavedProject, SavedProjectSourceInfo } from '../types/eil.ts';

const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function formatMonthShort(ym?: string): string {
  if (!ym) return '';
  const m = ym.match(/^(\d{4})-(\d{2})$/);
  if (!m) return ym;
  const idx = parseInt(m[2], 10) - 1;
  return `${MONTH_NAMES[idx] || m[2]} ${m[1]}`;
}

function formatSavedDate(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleDateString(undefined, {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
}

function fmtNum(val: number): string {
  const rounded = Math.round((Number(val) || 0) * 100) / 100;
  return Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(2).replace(/0$/, '');
}

function formatSourceSummary(sourceInfo?: SavedProjectSourceInfo | null): string[] {
  const parts: string[] = [];
  if (sourceInfo?.excel1) parts.push(`${sourceInfo.excel1.fileName}${sourceInfo.excel1.selectedSheet ? ` [${sourceInfo.excel1.selectedSheet}]` : ''}`);
  if (sourceInfo?.excel2) parts.push(`${sourceInfo.excel2.fileName}${sourceInfo.excel2.selectedSheet ? ` [${sourceInfo.excel2.selectedSheet}]` : ''}`);
  if (sourceInfo?.excel3) parts.push(`${sourceInfo.excel3.fileName}`);
  return parts;
}

interface SaveModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSave: (name: string, description: string) => Promise<void>;
  evaluationMonth: string;
  jobCount: number;
  discoveredJobCount?: number;
  totalManhours: number;
  sourceInfo?: SavedProjectSourceInfo | null;
  hasReviewData: boolean;
}

export const SaveProjectModal: React.FC<SaveModalProps> = ({
  isOpen,
  onClose,
  onSave,
  evaluationMonth,
  jobCount,
  discoveredJobCount,
  totalManhours,
  sourceInfo = null,
  hasReviewData,
}) => {
  const [name, setName] = useState('');
  const [description, setDescription] = useState('');
  const [isSaving, setIsSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const todayLabel = formatSavedDate(new Date().toISOString());

  useEffect(() => {
    if (isOpen) {
      const monthLabel = formatMonthShort(evaluationMonth) || evaluationMonth;
      setName(`EIL Review — ${monthLabel}`);
      setDescription('');
      setError(null);
    }
  }, [isOpen, evaluationMonth]);

  if (!isOpen) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!hasReviewData) {
      setError('Calculate and open Step 3 (Review & Download) before saving a project.');
      return;
    }
    if (!name.trim()) {
      setError('Please enter a project name.');
      return;
    }
    try {
      setIsSaving(true);
      setError(null);
      await onSave(name.trim(), description.trim());
      setName('');
      setDescription('');
      onClose();
    } catch (err: any) {
      setError(err.message || 'Failed to save project.');
    } finally {
      setIsSaving(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs">
      <div className="bg-white rounded-xl shadow-xl border border-slate-200 w-full max-w-md overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2 text-slate-900 font-semibold text-sm">
            <Save className="w-4 h-4 text-blue-700" />
            <span>Save Monthly Project</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-slate-400 hover:text-slate-700 cursor-pointer"
            aria-label="Close"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-5 space-y-4">
          {!hasReviewData && (
            <div className="p-3 bg-amber-50 border border-amber-200 rounded-lg text-xs text-amber-900 flex items-start gap-2">
              <AlertCircle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <span>
                Select jobs in Step 2 and calculate manhours in Step 3 before saving a monthly project.
              </span>
            </div>
          )}

          {error && (
            <div className="p-2.5 bg-rose-50 border border-rose-200 rounded-lg text-xs text-rose-700 flex items-center gap-1.5">
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
              <span>{error}</span>
            </div>
          )}

          {hasReviewData && (
            <div className="space-y-1.5 pb-2 border-b border-slate-100">
              <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 tabular-nums">
                <span>Date: {todayLabel}</span>
                <span aria-hidden="true">·</span>
                <span>{formatMonthShort(evaluationMonth)}</span>
                <span aria-hidden="true">·</span>
                <span>
                  {jobCount}
                  {discoveredJobCount && discoveredJobCount > jobCount
                    ? ` of ${discoveredJobCount}`
                    : ''}{' '}
                  job{jobCount === 1 ? '' : 's'}
                </span>
                <span aria-hidden="true">·</span>
                <span className="font-mono font-medium text-slate-700">{fmtNum(totalManhours)} MH</span>
              </div>
              {formatSourceSummary(sourceInfo).length > 0 && (
                <div className="text-[11px] text-slate-500 truncate">
                  Fetched: {formatSourceSummary(sourceInfo).join(' · ')}
                </div>
              )}
            </div>
          )}

          <div>
            <label htmlFor="project-name-input" className="block text-xs font-semibold text-slate-700 mb-1">
              Project Name <span className="text-rose-500">*</span>
            </label>
            <input
              type="text"
              id="project-name-input"
              value={name}
              onChange={(e) => setName(e.target.value)}
              disabled={!hasReviewData}
              placeholder="e.g. EIL Monthly Manhour — Nov 2026"
              className="w-full text-sm px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-600 outline-none disabled:bg-slate-50 disabled:text-slate-400"
              autoFocus
            />
            <p className="text-[11px] text-slate-500 mt-1">
              Saves Step 2 (fetched jobs, source info &amp; files for recalculation) + Step 3 (Review, Assigned WH &amp; Shortfall) for Quarterly &amp; Yearly rollups.
            </p>
          </div>

          <div>
            <label htmlFor="project-desc-input" className="block text-xs font-semibold text-slate-700 mb-1">
              Notes (Optional)
            </label>
            <textarea
              id="project-desc-input"
              value={description}
              onChange={(e) => setDescription(e.target.value)}
              disabled={!hasReviewData}
              placeholder="Optional note about this monthly review..."
              rows={2}
              className="w-full text-xs px-3 py-2 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-600 outline-none resize-none disabled:bg-slate-50 disabled:text-slate-400"
            />
          </div>

          <div className="pt-2 flex justify-end gap-2 border-t border-slate-100">
            <button
              type="button"
              onClick={onClose}
              className="px-3.5 py-2 text-xs font-medium text-slate-600 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="submit"
              id="confirm-save-project-btn"
              disabled={isSaving || !hasReviewData}
              className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors flex items-center gap-1.5 disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer"
            >
              <Check className="w-3.5 h-3.5" />
              <span>{isSaving ? 'Saving...' : 'Save Project'}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

interface LoadModalProps {
  isOpen: boolean;
  onClose: () => void;
  projects: SavedProject[];
  onLoad: (id: string) => Promise<void>;
  onRename: (id: string, newName: string) => Promise<void>;
  onDelete: (id: string) => Promise<void>;
  onOpenReports?: () => void;
}

export const LoadProjectModal: React.FC<LoadModalProps> = ({
  isOpen,
  onClose,
  projects,
  onLoad,
  onRename,
  onDelete,
  onOpenReports,
}) => {
  const [loadingId, setLoadingId] = useState<string | null>(null);
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [savingRename, setSavingRename] = useState(false);

  if (!isOpen) return null;

  const handleLoad = async (id: string) => {
    try {
      setLoadingId(id);
      await onLoad(id);
      onClose();
    } finally {
      setLoadingId(null);
    }
  };

  const startRename = (proj: SavedProject) => {
    setRenamingId(proj.id);
    setRenameDraft(proj.name);
  };

  const cancelRename = () => {
    setRenamingId(null);
    setRenameDraft('');
  };

  const commitRename = async (proj: SavedProject) => {
    const trimmed = renameDraft.trim();
    if (!trimmed) return;
    if (trimmed === proj.name) {
      cancelRename();
      return;
    }
    setSavingRename(true);
    try {
      await onRename(proj.id, trimmed);
      cancelRename();
    } finally {
      setSavingRename(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs">
      <div className="bg-white rounded-xl shadow-xl border border-slate-200 w-full max-w-2xl max-h-[80vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2 text-slate-900 font-semibold text-sm">
            <FolderOpen className="w-4 h-4 text-blue-700" />
            <span>Saved Monthly Projects</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-slate-400 hover:text-slate-700 cursor-pointer"
            aria-label="Close"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 flex-1 overflow-y-auto">
          {projects.length === 0 ? (
            <div className="text-center py-12 text-slate-500 text-xs">
              No saved review snapshots yet. Save from Step 3 (Review &amp; Download) to access it here anytime.
            </div>
          ) : (
            <div className="divide-y divide-slate-200 border border-slate-200 rounded-xl overflow-hidden">
              {projects.map((proj) => {
                const isRenaming = renamingId === proj.id;
                const jobCount =
                  proj.jobCount ?? Object.keys(proj.reviewItems || {}).length;
                const totalMh =
                  proj.totalManhours ??
                  Object.values(proj.reviewItems || {}).reduce<number>(
                    (sum, item: any) => sum + (Number(item?.total) || 0),
                    0
                  );
                const savedDateText = formatSavedDate(proj.savedAt || proj.createdAt || proj.updatedAt);

                return (
                  <div
                    key={proj.id}
                    className="p-4 bg-white hover:bg-slate-50/70 transition-colors flex flex-col sm:flex-row sm:items-center justify-between gap-3"
                  >
                    <div className="min-w-0 flex-1">
                      {isRenaming ? (
                        <div className="flex items-center gap-1.5">
                          <input
                            type="text"
                            value={renameDraft}
                            onChange={(e) => setRenameDraft(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') commitRename(proj);
                              if (e.key === 'Escape') cancelRename();
                            }}
                            aria-label={`Rename ${proj.name}`}
                            className="flex-1 min-w-0 h-8 px-2.5 text-sm font-medium text-slate-900 bg-white border border-blue-500 rounded-md focus:outline-none"
                            autoFocus
                          />
                          <button
                            type="button"
                            disabled={savingRename || !renameDraft.trim()}
                            onClick={() => commitRename(proj)}
                            className="h-8 px-2.5 text-xs font-medium bg-blue-700 hover:bg-blue-800 text-white rounded-md flex items-center gap-1 disabled:opacity-50 cursor-pointer"
                          >
                            <Check className="w-3.5 h-3.5" />
                            <span>Save</span>
                          </button>
                          <button
                            type="button"
                            onClick={cancelRename}
                            className="h-8 w-8 flex items-center justify-center text-slate-500 hover:bg-slate-100 rounded-md cursor-pointer"
                            title="Cancel rename"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      ) : (
                        <div className="flex items-center gap-1.5">
                          <h4 className="text-sm font-semibold text-slate-950 truncate">
                            {proj.name}
                          </h4>
                          <button
                            type="button"
                            onClick={() => startRename(proj)}
                            className="p-1 text-slate-400 hover:text-blue-700 hover:bg-blue-50 rounded transition-colors cursor-pointer shrink-0"
                            title="Rename project"
                            aria-label={`Rename ${proj.name}`}
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      )}

                      {proj.description && (
                        <p className="text-xs text-slate-500 mt-0.5 line-clamp-1">
                          {proj.description}
                        </p>
                      )}

                      <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-1.5 tabular-nums">
                        <span>Saved {savedDateText}</span>
                        <span aria-hidden="true">·</span>
                        <span>{formatMonthShort(proj.evaluationMonth)}</span>
                        <span aria-hidden="true">·</span>
                        <span>
                          {jobCount} job{jobCount === 1 ? '' : 's'}
                        </span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono font-medium text-slate-700">
                          {fmtNum(totalMh)} MH
                        </span>
                        {proj.totalShortfall !== null && proj.totalShortfall !== undefined && (
                          <>
                            <span aria-hidden="true">·</span>
                            <span
                              className={`font-mono font-medium ${
                                proj.totalShortfall < 0 ? 'text-rose-700' : 'text-amber-800'
                              }`}
                            >
                              Shortfall {fmtNum(proj.totalShortfall)} WH
                            </span>
                          </>
                        )}
                      </div>

                      {formatSourceSummary(proj.sourceInfo).length > 0 && (
                        <div className="text-[11px] text-slate-500 mt-1 truncate">
                          Fetched: {formatSourceSummary(proj.sourceInfo).join(' · ')}
                        </div>
                      )}
                    </div>

                    <div className="flex items-center gap-2 shrink-0">
                      <button
                        type="button"
                        onClick={() => handleLoad(proj.id)}
                        disabled={loadingId === proj.id || isRenaming}
                        className="h-8 px-3.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors disabled:opacity-50 cursor-pointer whitespace-nowrap"
                      >
                        {loadingId === proj.id ? 'Opening...' : 'Open Project'}
                      </button>
                      <button
                        type="button"
                        onClick={() => onDelete(proj.id)}
                        disabled={isRenaming}
                        className="h-8 w-8 flex items-center justify-center text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors cursor-pointer"
                        title="Delete project"
                        aria-label={`Delete ${proj.name}`}
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          {onOpenReports ? (
            <button
              type="button"
              onClick={() => {
                onClose();
                onOpenReports();
              }}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg transition-colors cursor-pointer"
            >
              <BarChart3 className="w-3.5 h-3.5" />
              <span>Quarterly &amp; Yearly Shortfall</span>
            </button>
          ) : (
            <span />
          )}
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded-lg transition-colors cursor-pointer"
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
};
