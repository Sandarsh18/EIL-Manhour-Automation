import React, { useRef, useState } from 'react';
import {
  Upload,
  FileSpreadsheet,
  Eye,
  RefreshCw,
  Trash2,
  SlidersHorizontal,
  ArrowRight,
  AlertCircle,
  Loader2,
} from 'lucide-react';
import { WorkbooksState, WorkbookMetadata, WorkbookType, MappingsState } from '../types/eil.ts';
import { QuickPreviewModal } from './QuickPreviewModal.tsx';

interface Step1UploadViewProps {
  workbooks: WorkbooksState;
  mappings: MappingsState;
  onUpload: (type: WorkbookType, file: File) => Promise<void>;
  onDelete: (type: WorkbookType) => Promise<void>;
  onOpenColumnsDrawer: () => void;
  onProceed: () => void;
  isProcessing?: boolean;
}

interface UploadSlotProps {
  type: WorkbookType;
  title: string;
  subtitle: string;
  optional?: boolean;
  compact?: boolean;
  metadata: WorkbookMetadata | null;
  onUpload: (type: WorkbookType, file: File) => Promise<void>;
  onDelete: (type: WorkbookType) => Promise<void>;
  onInspect: (meta: WorkbookMetadata) => void;
}

const UploadSlot: React.FC<UploadSlotProps> = ({
  type,
  title,
  subtitle,
  optional = false,
  compact = false,
  metadata,
  onUpload,
  onDelete,
  onInspect,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const handleFile = async (file?: File) => {
    if (!file) return;
    const ext = file.name.split('.').pop()?.toLowerCase();
    if (!ext || !['xlsx', 'xls', 'xlsm', 'csv'].includes(ext)) {
      setErrorMsg('Please select a valid Excel file (.xlsx or .xls).');
      return;
    }

    setErrorMsg(null);
    setIsUploading(true);
    try {
      await onUpload(type, file);
    } catch (err: any) {
      setErrorMsg(err?.message || 'Could not process file.');
    } finally {
      setIsUploading(false);
      if (inputRef.current) inputRef.current.value = '';
    }
  };

  const activeSheet =
    metadata?.sheets.find((s) => s.name === metadata.activeSheet) || metadata?.sheets[0];

  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={() => setIsDragging(false)}
      onDrop={(e) => {
        e.preventDefault();
        setIsDragging(false);
        handleFile(e.dataTransfer.files?.[0]);
      }}
      className={`bg-white border rounded-xl transition-colors ${
        isDragging
          ? 'border-blue-600 bg-blue-50/40'
          : metadata?.validationStatus === 'ERROR'
          ? 'border-rose-300'
          : 'border-slate-200'
      } ${compact ? 'p-4' : 'p-6'}`}
    >
      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xls,.xlsm,.csv"
        onChange={(e) => handleFile(e.target.files?.[0])}
        className="hidden"
        id={`upload-input-${type}`}
      />

      {!metadata ? (
        <div
          className={
            compact
              ? 'flex flex-col sm:flex-row sm:items-center justify-between gap-4'
              : 'flex flex-col items-center text-center py-4'
          }
        >
          <div className={compact ? 'flex items-center gap-3.5 min-w-0' : 'flex flex-col items-center'}>
            <div
              className={`rounded-lg bg-slate-100 text-slate-600 flex items-center justify-center shrink-0 ${
                compact ? 'w-10 h-10' : 'w-11 h-11 mb-3'
              }`}
            >
              {isUploading ? (
                <Loader2 className="w-5 h-5 animate-spin text-blue-700" />
              ) : (
                <Upload className="w-5 h-5" />
              )}
            </div>
            <div className="min-w-0">
              <div className={`flex items-center gap-2 ${compact ? '' : 'justify-center'}`}>
                <h3 className="text-sm font-semibold text-slate-900">{title}</h3>
                {optional && (
                  <span className="text-xs text-slate-400 font-normal">Optional</span>
                )}
              </div>
              <p className="text-xs text-slate-500 mt-0.5">{subtitle}</p>
            </div>
          </div>

          <button
            type="button"
            disabled={isUploading}
            onClick={() => inputRef.current?.click()}
            className={`px-4 py-2 text-xs font-medium rounded-lg border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              compact
                ? 'text-slate-700 bg-white hover:bg-slate-50 border-slate-200'
                : 'mt-5 text-blue-700 bg-blue-50/70 hover:bg-blue-100/80 border-blue-200'
            }`}
          >
            {isUploading ? 'Reading...' : 'Choose File'}
          </button>
        </div>
      ) : (
        <div
          className={
            compact
              ? 'flex flex-col sm:flex-row sm:items-center justify-between gap-4'
              : 'space-y-4'
          }
        >
          <div className="flex items-start gap-3 min-w-0">
            <div className="w-10 h-10 rounded-lg bg-emerald-50 text-emerald-700 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div className="min-w-0 flex-1">
              <div className="flex items-center gap-2">
                <span className="text-xs font-medium text-slate-500">{title}</span>
                {optional && <span className="text-xs text-slate-400">· Optional</span>}
              </div>
              <p
                className="text-sm font-semibold text-slate-900 truncate mt-0.5"
                title={metadata.fileName}
              >
                {metadata.fileName}
              </p>
              <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-500 mt-1 tabular-nums">
                <span>{metadata.activeSheet || 'Sheet1'}</span>
                <span aria-hidden="true">·</span>
                <span>{activeSheet?.rowCount ?? 0} rows</span>
                <span aria-hidden="true">·</span>
                <span>{activeSheet?.columnCount ?? 0} cols</span>
                {metadata.validationStatus === 'ERROR' && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span className="text-rose-600 font-medium">Invalid file</span>
                  </>
                )}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => onInspect(metadata)}
              className="h-8 px-3 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-1.5 transition-colors cursor-pointer"
            >
              <Eye className="w-3.5 h-3.5 text-slate-500" />
              Inspect
            </button>
            <button
              type="button"
              disabled={isUploading}
              onClick={() => inputRef.current?.click()}
              className="h-8 px-3 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-1.5 transition-colors cursor-pointer"
            >
              {isUploading ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <RefreshCw className="w-3.5 h-3.5 text-slate-500" />
              )}
              Replace
            </button>
            <button
              type="button"
              onClick={() => onDelete(type)}
              className="h-8 w-8 flex items-center justify-center text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors cursor-pointer"
              title={`Remove ${title}`}
              aria-label={`Remove ${title}`}
            >
              <Trash2 className="w-4 h-4" />
            </button>
          </div>
        </div>
      )}

      {(errorMsg || (metadata?.validationErrors?.length ?? 0) > 0) && (
        <div className="mt-3 pt-3 border-t border-rose-100 flex items-start gap-2 text-xs text-rose-600">
          <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
          <span>{errorMsg || metadata?.validationErrors[0]}</span>
        </div>
      )}
    </div>
  );
};

export const Step1UploadView: React.FC<Step1UploadViewProps> = ({
  workbooks,
  mappings,
  onUpload,
  onDelete,
  onOpenColumnsDrawer,
  onProceed,
  isProcessing = false,
}) => {
  const [inspectTarget, setInspectTarget] = useState<WorkbookMetadata | null>(null);

  const hasSource = Boolean(workbooks.excel1 || workbooks.excel2);
  const uploadedList = [workbooks.excel1, workbooks.excel2, workbooks.excel3].filter(
    Boolean
  ) as WorkbookMetadata[];
  const hasParseError = uploadedList.some((w) => w.validationStatus === 'ERROR');

  const mappingIssueCount = (['excel1', 'excel2', 'excel3'] as WorkbookType[]).filter((t) => {
    if (!workbooks[t]) return false;
    return mappings[t] && !mappings[t].isValid;
  }).length;

  const canProceed = hasSource && !hasParseError && !isProcessing;

  return (
    <div className="max-w-4xl mx-auto space-y-6">
      {/* Clean Page Title */}
      <div>
        <h1 className="text-2xl font-bold text-slate-900 tracking-tight">Upload Excel Files</h1>
        <p className="text-sm text-slate-500 mt-1">
          Upload Consolidated Report, Call Logs, or both. Manhour Template is optional.
        </p>
      </div>

      {/* Primary Source Files Grid */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <UploadSlot
          type="excel1"
          title="Consolidated Report"
          subtitle="Running orders, OCS dates, FD follow-up"
          metadata={workbooks.excel1}
          onUpload={onUpload}
          onDelete={onDelete}
          onInspect={setInspectTarget}
        />

        <UploadSlot
          type="excel2"
          title="Call Logs"
          subtitle="Inspection visits, QAP approvals, review dates"
          metadata={workbooks.excel2}
          onUpload={onUpload}
          onDelete={onDelete}
          onInspect={setInspectTarget}
        />
      </div>

      {/* Optional Template File */}
      <UploadSlot
        type="excel3"
        title="Manhour Template"
        subtitle="Optional — leave empty to generate a fresh statement automatically"
        optional
        compact
        metadata={workbooks.excel3}
        onUpload={onUpload}
        onDelete={onDelete}
        onInspect={setInspectTarget}
      />

      {/* Clean Action Bar */}
      <div className="pt-2 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3">
        <div>
          {uploadedList.length > 0 && (
            <button
              type="button"
              id="edit-columns-btn"
              onClick={onOpenColumnsDrawer}
              className={`h-10 px-4 text-xs font-medium rounded-lg border flex items-center justify-center gap-2 transition-colors cursor-pointer ${
                mappingIssueCount > 0
                  ? 'border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100/70'
                  : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" />
              <span>
                {mappingIssueCount > 0
                  ? `Edit Columns (${mappingIssueCount} needs check)`
                  : 'Edit Columns'}
              </span>
            </button>
          )}
        </div>

        <button
          type="button"
          id="proceed-step2-btn"
          disabled={!canProceed}
          onClick={onProceed}
          className={`h-10 px-5 text-sm font-medium rounded-lg flex items-center justify-center gap-2 transition-colors whitespace-nowrap ${
            canProceed
              ? 'bg-blue-700 hover:bg-blue-800 text-white cursor-pointer'
              : 'bg-slate-200 text-slate-400 cursor-not-allowed'
          }`}
        >
          {isProcessing ? (
            <>
              <Loader2 className="w-4 h-4 animate-spin" />
              <span>Loading Jobs...</span>
            </>
          ) : (
            <>
              <span>Next: Select Jobs</span>
              <ArrowRight className="w-4 h-4" />
            </>
          )}
        </button>
      </div>

      <QuickPreviewModal metadata={inspectTarget} onClose={() => setInspectTarget(null)} />
    </div>
  );
};
