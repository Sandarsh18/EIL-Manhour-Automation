import React, { useState, useEffect } from 'react';
import { X, AlertCircle, Check } from 'lucide-react';
import { WorkbooksState, MappingsState, WorkbookType, ColumnMappingField } from '../types/eil.ts';

interface ColumnMappingDrawerProps {
  isOpen: boolean;
  onClose: () => void;
  workbooks: WorkbooksState;
  mappings: MappingsState;
  onUpdateMapping: (
    type: WorkbookType,
    sheetName: string,
    fields: ColumnMappingField[]
  ) => Promise<void>;
}

const LABELS: Record<WorkbookType, string> = {
  excel1: 'Consolidated Report',
  excel2: 'Call Logs',
  excel3: 'Manhour Template',
};

export const ColumnMappingDrawer: React.FC<ColumnMappingDrawerProps> = ({
  isOpen,
  onClose,
  workbooks,
  mappings,
  onUpdateMapping,
}) => {
  const uploadedTypes = (['excel1', 'excel2', 'excel3'] as WorkbookType[]).filter(
    (t) => Boolean(workbooks[t])
  );

  const [activeTab, setActiveTab] = useState<WorkbookType>(uploadedTypes[0] || 'excel1');
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    if (isOpen && uploadedTypes.length > 0 && !uploadedTypes.includes(activeTab)) {
      setActiveTab(uploadedTypes[0]);
    }
  }, [isOpen, workbooks.excel1, workbooks.excel2, workbooks.excel3]);

  if (!isOpen) return null;

  const activeWorkbook = workbooks[activeTab];
  const activeMapping = mappings[activeTab];
  const activeSheet =
    activeWorkbook?.sheets.find((s) => s.name === activeMapping?.selectedSheet) ||
    activeWorkbook?.sheets[0];
  const headers = activeSheet?.headers || [];

  const handleSheetChange = async (newSheetName: string) => {
    if (!activeMapping) return;
    setSaving(true);
    try {
      await onUpdateMapping(activeTab, newSheetName, activeMapping.fields);
    } finally {
      setSaving(false);
    }
  };

  const handleFieldChange = async (canonicalField: string, mappedHeader: string) => {
    if (!activeMapping) return;
    setSaving(true);
    try {
      const updatedFields = activeMapping.fields.map((f) =>
        f.canonicalField === canonicalField
          ? {
              ...f,
              mappedHeader: mappedHeader || null,
              confidence: mappedHeader ? ('HIGH' as const) : ('UNMAPPED' as const),
            }
          : f
      );
      await onUpdateMapping(activeTab, activeMapping.selectedSheet, updatedFields);
    } finally {
      setSaving(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex justify-end bg-slate-900/40 backdrop-blur-[1px]">
      <div className="w-full max-w-xl bg-white h-full border-l border-slate-200 flex flex-col shadow-xl">
        {/* Drawer Header */}
        <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
          <div>
            <h2 className="text-base font-bold text-slate-900">Edit Column Mapping</h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Columns are auto-detected. Adjust any mismatch below.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer"
            aria-label="Close drawer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Uploaded Workbook Tabs */}
        {uploadedTypes.length > 0 && (
          <div className="px-6 pt-3 border-b border-slate-200 flex items-center gap-1">
            {uploadedTypes.map((type) => {
              const isSelected = activeTab === type;
              const isValid = mappings[type]?.isValid ?? true;
              return (
                <button
                  key={type}
                  type="button"
                  onClick={() => setActiveTab(type)}
                  className={`px-3 py-2 text-xs font-medium border-b-2 transition-colors whitespace-nowrap flex items-center gap-1.5 cursor-pointer ${
                    isSelected
                      ? 'border-blue-700 text-blue-700'
                      : 'border-transparent text-slate-500 hover:text-slate-800'
                  }`}
                >
                  <span>{LABELS[type]}</span>
                  {!isValid && <AlertCircle className="w-3.5 h-3.5 text-rose-600" />}
                </button>
              );
            })}
          </div>
        )}

        {/* Drawer Body */}
        <div className="flex-1 overflow-y-auto px-6 py-5 space-y-5">
          {!activeWorkbook || !activeMapping ? (
            <p className="text-sm text-slate-500">Upload a file first to configure columns.</p>
          ) : (
            <>
              {/* Worksheet selector */}
              <div className="flex items-center justify-between gap-4 pb-4 border-b border-slate-100">
                <label
                  htmlFor="drawer-sheet-select"
                  className="text-xs font-medium text-slate-700"
                >
                  Worksheet
                </label>
                <select
                  id="drawer-sheet-select"
                  value={activeMapping.selectedSheet}
                  onChange={(e) => handleSheetChange(e.target.value)}
                  disabled={saving}
                  className="h-9 px-3 text-xs font-medium text-slate-800 bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-blue-600 max-w-xs"
                >
                  {activeWorkbook.sheets.map((s) => (
                    <option key={s.name} value={s.name}>
                      {s.name} ({s.rowCount} rows)
                    </option>
                  ))}
                </select>
              </div>

              {/* Validation Error Summary */}
              {activeMapping.validationErrors.length > 0 && (
                <div className="p-3 bg-rose-50 border border-rose-200 rounded-lg text-xs text-rose-700 space-y-1">
                  {activeMapping.validationErrors.map((err, i) => (
                    <div key={i} className="flex items-start gap-2">
                      <AlertCircle className="w-3.5 h-3.5 shrink-0 mt-0.5" />
                      <span>{err}</span>
                    </div>
                  ))}
                </div>
              )}

              {/* Clean 2-Column Field Mapping List */}
              <div className="divide-y divide-slate-100">
                {activeMapping.fields.map((field) => {
                  const isMapped = Boolean(field.mappedHeader);
                  return (
                    <div
                      key={field.canonicalField}
                      className="py-3 flex items-center justify-between gap-4"
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5 text-sm font-medium text-slate-800">
                          <span className="truncate">{field.label}</span>
                          {field.required && <span className="text-rose-600">*</span>}
                        </div>
                      </div>

                      <div className="flex items-center gap-2 shrink-0">
                        <select
                          value={field.mappedHeader || ''}
                          onChange={(e) =>
                            handleFieldChange(field.canonicalField, e.target.value)
                          }
                          disabled={saving}
                          className={`h-8 px-2.5 text-xs rounded-lg border focus:outline-none focus:border-blue-600 w-52 ${
                            !isMapped && field.required
                              ? 'border-rose-300 bg-rose-50/40 text-rose-700'
                              : 'border-slate-200 bg-white text-slate-800'
                          }`}
                        >
                          <option value="">-- Not mapped --</option>
                          {activeTab === 'excel3' &&
                            (field.canonicalField === 'orders_fd' ||
                              field.canonicalField === 'ocs_done') && (
                              <option value="[Auto-create in Excel 3]">
                                Auto-create column
                              </option>
                            )}
                          {headers.map((hdr) => (
                            <option key={hdr} value={hdr}>
                              {hdr}
                            </option>
                          ))}
                        </select>
                        {isMapped ? (
                          <Check className="w-4 h-4 text-emerald-600 shrink-0" />
                        ) : (
                          <span className="w-4 shrink-0" />
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </div>

        {/* Drawer Footer */}
        <div className="px-6 py-3.5 border-t border-slate-200 bg-slate-50 flex items-center justify-between">
          <span className="text-xs text-slate-500">
            {saving ? 'Saving changes...' : 'Changes apply immediately'}
          </span>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-lg transition-colors cursor-pointer"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
};
