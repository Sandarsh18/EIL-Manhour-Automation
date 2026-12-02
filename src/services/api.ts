import {
  WorkbookMetadata,
  WorkbookType,
  WorkbooksState,
  SavedProject,
  MappingsState,
  JobReconciliationSummary,
  JobCalculationResult,
  ReviewItem,
  OutputValidationReport,
  SavedProjectSourceInfo,
  RollupPeriodMode,
  QuarterNumber,
} from '../types/eil.ts';
import { LocalEilEngine } from './localEngine.ts';

interface ApiResponse<T> {
  success: boolean;
  data?: T;
  error?: string;
  message?: string;
}

class ProxyOrNetworkError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ProxyOrNetworkError';
  }
}

let useLocalMode = false;

function isFallbackError(err: unknown): boolean {
  return err instanceof ProxyOrNetworkError;
}

/**
 * Hardened Central Request Helper
 * Sends credentials, validates Content-Type, and signals ProxyOrNetworkError
 * when a hosting proxy returns HTML or the API server is unreachable so
 * callers can seamlessly run the exact same authoritative engine locally.
 */
async function apiRequest<T>(
  url: string,
  options: RequestInit = {},
  includeEnvelope = false
): Promise<T> {
  const method = options.method || 'GET';
  let response: Response;

  try {
    response = await fetch(url, {
      credentials: 'include',
      ...options,
    });
  } catch (netErr: any) {
    throw new ProxyOrNetworkError(
      `Network connection failure: Unable to reach the EIL API server at ${url}. ${netErr.message || ''}`
    );
  }

  const contentType = response.headers.get('content-type') || '';

  if (!contentType.includes('application/json')) {
    const rawText = await response.text();
    const snippet = rawText.slice(0, 160).replace(/\s+/g, ' ').trim();
    throw new ProxyOrNetworkError(
      `API endpoint ${method} ${url} returned ${contentType || 'non-JSON'} (HTTP ${response.status}): "${snippet}"`
    );
  }

  let json: ApiResponse<T>;
  try {
    json = await response.json();
  } catch (parseErr: any) {
    throw new ProxyOrNetworkError(
      `Failed to parse server JSON response from ${method} ${url}: ${parseErr.message}`
    );
  }

  if (!response.ok || !json.success) {
    const errObj = (json as any)?.error;
    const msg =
      typeof errObj === 'object' && errObj !== null
        ? errObj.message || errObj.code || JSON.stringify(errObj)
        : json.error || `Server responded with status ${response.status} for ${method} ${url}`;
    throw new Error(msg);
  }

  if (includeEnvelope && json.data && typeof json.data === 'object' && !Array.isArray(json.data)) {
    return {
      ...(json as any),
      ...json.data,
    } as T;
  }

  return json.data as T;
}

async function withFallback<T>(
  serverFn: () => Promise<T>,
  localFn: () => T | Promise<T>
): Promise<T> {
  if (useLocalMode) {
    return await localFn();
  }
  try {
    return await serverFn();
  } catch (err) {
    if (isFallbackError(err)) {
      useLocalMode = true;
      return await localFn();
    }
    throw err;
  }
}

export const EilApi = {
  // Step 1: Workbooks
  async fetchWorkbooks(): Promise<WorkbooksState> {
    return withFallback(
      () => apiRequest<WorkbooksState>('/api/workbooks'),
      () => LocalEilEngine.getWorkbooksState()
    );
  },

  async uploadWorkbook(type: WorkbookType, file: File): Promise<WorkbookMetadata> {
    // Always mirror bytes into LocalEilEngine first so seamless fallback never loses uploaded files
    const arrayBuffer = await file.arrayBuffer();
    const bytes = new Uint8Array(arrayBuffer);
    const localMeta = LocalEilEngine.saveUploadedWorkbook(type, file.name, bytes);

    if (useLocalMode) {
      return localMeta;
    }

    try {
      const formData = new FormData();
      formData.append('file', file);
      return await apiRequest<WorkbookMetadata>(`/api/workbooks/upload/${type}`, {
        method: 'POST',
        body: formData,
      });
    } catch (err) {
      if (isFallbackError(err)) {
        useLocalMode = true;
        return localMeta;
      }
      throw err;
    }
  },

  async deleteWorkbook(type: WorkbookType): Promise<void> {
    LocalEilEngine.deleteWorkbook(type);
    await withFallback(
      () => apiRequest<{ message: string }>(`/api/workbooks/${type}`, { method: 'DELETE' }),
      () => undefined
    );
  },

  async resetWorkbooks(): Promise<void> {
    LocalEilEngine.resetAllWorkbooks();
    await withFallback(
      () => apiRequest<{ message: string }>('/api/workbooks/reset', { method: 'POST' }),
      () => undefined
    );
  },

  // Step 2: Column Mappings
  async getMappings(): Promise<MappingsState> {
    return withFallback(
      () => apiRequest<MappingsState>('/api/mappings'),
      () => LocalEilEngine.getMappingsState()
    );
  },

  async updateMapping(
    type: WorkbookType,
    selectedSheet: string,
    fields: any[]
  ): Promise<MappingsState> {
    const localUpdated = LocalEilEngine.updateMapping(type, selectedSheet, fields);
    return withFallback(
      () =>
        apiRequest<MappingsState>(`/api/mappings/${type}`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ selectedSheet, fields }),
        }),
      () => localUpdated
    );
  },

  async validateMappings(): Promise<{ isValid: boolean; errors: string[]; warnings: string[] }> {
    return withFallback(
      () =>
        apiRequest<{ isValid: boolean; errors: string[]; warnings: string[] }>(
          '/api/mappings/validate',
          { method: 'POST' }
        ),
      () => LocalEilEngine.validateMappings()
    );
  },

  // Step 3: Job Reconciliation
  async reconcileJobs(evaluationMonth?: string): Promise<JobReconciliationSummary> {
    const query = evaluationMonth
      ? `?evaluationMonth=${encodeURIComponent(evaluationMonth)}`
      : '';
    return withFallback(
      () => apiRequest<JobReconciliationSummary>(`/api/jobs/reconcile${query}`),
      () => LocalEilEngine.reconcileJobs(evaluationMonth)
    );
  },

  // Step 4: Rule Analysis
  async runRuleAnalysis(
    selectedJobs: string[],
    evaluationMonth: string
  ): Promise<Record<string, JobCalculationResult>> {
    return withFallback(
      () =>
        apiRequest<Record<string, JobCalculationResult>>('/api/analysis/run', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ selectedJobs, evaluationMonth }),
        }),
      () => LocalEilEngine.runRuleAnalysis(selectedJobs, evaluationMonth)
    );
  },

  // Step 5: Review & Approval
  async getReviewItems(): Promise<Record<string, ReviewItem>> {
    return withFallback(
      () => apiRequest<Record<string, ReviewItem>>('/api/review'),
      () => LocalEilEngine.getReviewItems()
    );
  },

  async updateReviewItem(
    jobNumber: string,
    updates: Partial<ReviewItem>
  ): Promise<ReviewItem> {
    return withFallback(
      () =>
        apiRequest<ReviewItem>(`/api/review/${encodeURIComponent(jobNumber)}`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(updates),
        }),
      () => LocalEilEngine.updateReviewItem(jobNumber, updates)
    );
  },

  async approveAllReviews(): Promise<Record<string, ReviewItem>> {
    return withFallback(
      () =>
        apiRequest<Record<string, ReviewItem>>('/api/review/approve-all', {
          method: 'POST',
        }),
      () => LocalEilEngine.approveAllReviews()
    );
  },

  async unapproveAllReviews(): Promise<Record<string, ReviewItem>> {
    return withFallback(
      () =>
        apiRequest<Record<string, ReviewItem>>('/api/review/unapprove-all', {
          method: 'POST',
        }),
      () => LocalEilEngine.unapproveAllReviews()
    );
  },

  async deleteAllReviews(): Promise<Record<string, ReviewItem>> {
    return withFallback(
      () =>
        apiRequest<Record<string, ReviewItem>>('/api/review/delete-all', {
          method: 'POST',
        }),
      () => LocalEilEngine.deleteAllReviews()
    );
  },

  async deleteReviewItem(jobNumber: string): Promise<Record<string, ReviewItem>> {
    return withFallback(
      () =>
        apiRequest<Record<string, ReviewItem>>(`/api/review/${encodeURIComponent(jobNumber)}`, {
          method: 'DELETE',
        }),
      () => LocalEilEngine.deleteReviewItem(jobNumber)
    );
  },

  async getSessionState(): Promise<{
    workbooks: any;
    mappings: any;
    reconciliation?: JobReconciliationSummary | null;
    sourceInfo?: SavedProjectSourceInfo | null;
    currentStep: number;
    evaluationMonth: string;
    selectedJobs: string[];
    calculations: Record<string, any>;
    reviewItems: Record<string, ReviewItem>;
    outputReport: OutputValidationReport | null;
  }> {
    return withFallback(
      () => apiRequest<any>('/api/session/state'),
      () => LocalEilEngine.getSessionState()
    );
  },

  // Step 6: Output Generation
  async generateOutput(): Promise<OutputValidationReport> {
    return withFallback(
      async () => {
        const res = await apiRequest<any>('/api/output/generate', { method: 'POST' }, true);

        const report: OutputValidationReport = res?.report || res?.data || res;

        if (
          !report ||
          (!report.status &&
            !report.checks &&
            !report.reportMetadata &&
            typeof report.totalJobsUpdated !== 'number')
        ) {
          throw new Error('Output generation failed to return report metadata.');
        }

        if (res.reportMetadata && !report.reportMetadata) {
          report.reportMetadata = res.reportMetadata;
        }
        if (res.outputFile && !report.outputFile) {
          report.outputFile = res.outputFile;
        }
        if (res.generatedOutput && !report.generatedOutput) {
          report.generatedOutput = res.generatedOutput;
        }
        if (res.downloadUrl && !report.outputDownloadUrl) {
          report.outputDownloadUrl = res.downloadUrl;
        }

        return report;
      },
      () => LocalEilEngine.generateOutput()
    );
  },

  async downloadOutputBlob(): Promise<{ blob: Blob; fileName: string }> {
    if (useLocalMode) {
      return LocalEilEngine.downloadOutputBlob();
    }

    try {
      const res = await fetch(`/api/output/download?t=${Date.now()}`, {
        credentials: 'include',
        headers: {
          'Cache-Control': 'no-cache, no-store, must-revalidate',
          Pragma: 'no-cache',
        },
      });

      const contentType = res.headers.get('content-type') || '';
      if (contentType.includes('text/html')) {
        useLocalMode = true;
        return LocalEilEngine.downloadOutputBlob();
      }

      if (!res.ok) {
        let errMsg = 'Output workbook is not available because generation failed.';
        try {
          const json = await res.json();
          if (json.error) {
            errMsg =
              typeof json.error === 'object' ? json.error.message || json.error.code : json.error;
          }
        } catch {
          // ignore
        }
        throw new Error(errMsg);
      }

      const disposition = res.headers.get('Content-Disposition');
      let fileName = 'EIL_Manhour_Audit_Output.xlsx';
      if (disposition) {
        const match = disposition.match(/filename[^;=\n]*=((['"]).*?\2|[^;\n]*)/);
        if (match && match[1]) {
          fileName = match[1].replace(/['"]/g, '').trim();
        }
      }

      const blob = await res.blob();
      if (blob.size === 0) {
        throw new Error('Downloaded file is empty. Generation must be executed first.');
      }

      return { blob, fileName };
    } catch (err: any) {
      if (err instanceof TypeError || isFallbackError(err)) {
        useLocalMode = true;
        return LocalEilEngine.downloadOutputBlob();
      }
      throw err;
    }
  },

  getOutputDownloadUrl(): string {
    return `/api/output/download?t=${Date.now()}`;
  },

  // Workflow State & Evaluation Month
  async syncWorkflowStep(step: number, evaluationMonth?: string): Promise<void> {
    LocalEilEngine.syncWorkflowStep(step, evaluationMonth);
    await withFallback(
      () =>
        apiRequest('/api/workflow/step', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ step, evaluationMonth }),
        }),
      () => undefined
    );
  },

  // Projects
  async listProjects(): Promise<SavedProject[]> {
    return withFallback(
      () => apiRequest<SavedProject[]>('/api/projects'),
      () => LocalEilEngine.listProjects()
    );
  },

  async saveProject(name: string, description?: string): Promise<SavedProject> {
    return withFallback(
      () =>
        apiRequest<SavedProject>('/api/projects/save', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ name, description }),
        }),
      () => LocalEilEngine.saveProject(name, description)
    );
  },

  async renameProject(id: string, name: string): Promise<SavedProject> {
    return withFallback(
      () =>
        apiRequest<SavedProject>(`/api/projects/${encodeURIComponent(id)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ name }),
        }),
      async () => {
        const updated = await LocalEilEngine.renameProject(id, name);
        if (!updated) throw new Error('Project not found');
        return updated;
      }
    );
  },

  async loadProject(id: string): Promise<SavedProject> {
    return withFallback(
      () => apiRequest<SavedProject>(`/api/projects/load/${id}`, { method: 'POST' }),
      async () => {
        const proj = await LocalEilEngine.loadProject(id);
        if (!proj) throw new Error('Project not found');
        return proj;
      }
    );
  },

  async deleteProject(id: string): Promise<void> {
    await withFallback(
      () => apiRequest<{ message: string }>(`/api/projects/${id}`, { method: 'DELETE' }),
      async () => {
        await LocalEilEngine.deleteProject(id);
        return { message: 'Project deleted.' };
      }
    );
  },

  async exportShortfallReportBlob(params: {
    mode: RollupPeriodMode;
    year: number;
    quarter?: QuarterNumber;
    monthProjectOverrides?: Record<string, string | null>;
    includeActiveWorkspace?: boolean;
    projects?: SavedProject[];
  }): Promise<{ blob: Blob; fileName: string }> {
    if (useLocalMode) {
      return LocalEilEngine.exportShortfallReportBlob(params);
    }
    try {
      const res = await fetch('/api/reports/shortfall/export', {
        method: 'POST',
        credentials: 'include',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          mode: params.mode,
          year: params.year,
          quarter: params.quarter,
          monthProjectOverrides: params.monthProjectOverrides || {},
          includeActiveWorkspace: Boolean(params.includeActiveWorkspace),
        }),
      });

      const contentType = res.headers.get('content-type') || '';
      if (contentType.includes('text/html')) {
        useLocalMode = true;
        return LocalEilEngine.exportShortfallReportBlob(params);
      }

      if (!res.ok) {
        let errMsg = 'Could not generate shortfall consolidation Excel file.';
        try {
          const json = await res.json();
          if (json?.error) errMsg = String(json.error);
        } catch {
          // ignore
        }
        throw new Error(errMsg);
      }

      const disposition = res.headers.get('Content-Disposition');
      let fileName =
        params.mode === 'QUARTERLY'
          ? `EIL_Shortfall_Q${params.quarter || 1}_${params.year}.xlsx`
          : `EIL_Shortfall_Year_${params.year}.xlsx`;
      if (disposition) {
        const match = disposition.match(/filename[^;=\n]*=((['"]).*?\2|[^;\n]*)/);
        if (match && match[1]) {
          fileName = match[1].replace(/['"]/g, '').trim();
        }
      }

      const blob = await res.blob();
      if (blob.size === 0) {
        throw new Error('Generated shortfall workbook was empty.');
      }
      return { blob, fileName };
    } catch (err: any) {
      if (err instanceof TypeError || isFallbackError(err)) {
        useLocalMode = true;
        return LocalEilEngine.exportShortfallReportBlob(params);
      }
      throw err;
    }
  },

  // Date Check
  async validateDate(dateVal: any, evaluationMonth: string): Promise<any> {
    return withFallback(
      () =>
        apiRequest('/api/validate-date', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ dateVal, evaluationMonth }),
        }),
      () => LocalEilEngine.validateDate(dateVal, evaluationMonth)
    );
  },
};
