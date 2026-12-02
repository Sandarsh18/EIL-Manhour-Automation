import {
  WorkbookMetadata,
  WorkbookType,
  WorkbooksState,
  SavedProject,
  MappingsState,
  WorkbookMappingConfig,
  JobReconciliationSummary,
  JobCalculationResult,
  ReviewItem,
  OutputValidationReport,
  GeneratedOutputMetadata,
  ReportMetadata,
  OutputFileMetadata,
  SavedProjectSourceInfo,
  RollupPeriodMode,
  QuarterNumber,
} from '../types/eil.ts';
import {
  ExcelService,
  normalizeJobNumber,
  isValidJobNumber,
} from '../../server/excelService.ts';
import { EilDateParser } from '../../server/dateParser.ts';
import { buildProjectSourceInfo, computeShortfallRollup } from '../../server/shortfallRollup.ts';
import { getCurrentMonthInTimeZone } from '../utils/timezoneMonth.ts';

const PROJECTS_STORAGE_KEY = 'eil_audit_saved_projects_v2';
const IDB_NAME = 'eil_audit_project_buffers_db';
const IDB_STORE = 'project_workbooks';

interface ProjectBufferBundle {
  excel1?: ArrayBuffer;
  excel2?: ArrayBuffer;
  excel3?: ArrayBuffer;
}

function openProjectDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') return Promise.resolve(null);
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(IDB_STORE)) {
          db.createObjectStore(IDB_STORE);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

async function saveProjectBuffersIdb(projectId: string, bundle: ProjectBufferBundle): Promise<void> {
  const db = await openProjectDb();
  if (!db) return;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(bundle, projectId);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
}

async function loadProjectBuffersIdb(projectId: string): Promise<ProjectBufferBundle | null> {
  const db = await openProjectDb();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(projectId);
      req.onsuccess = () => resolve((req.result as ProjectBufferBundle) || null);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

async function deleteProjectBuffersIdb(projectId: string): Promise<void> {
  const db = await openProjectDb();
  if (!db) return;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).delete(projectId);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
}

function toArrayBufferCopy(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

/**
 * Authoritative In-Browser EIL Engine.
 * Executes the exact same ExcelService + EilDateParser logic locally whenever
 * backend API calls are blocked or intercepted by a hosting/proxy HTML page.
 */
export class LocalEilEngine {
  private static workbooksState: WorkbooksState = {
    excel1: null,
    excel2: null,
    excel3: null,
  };
  private static rawBuffers: Map<WorkbookType, Uint8Array> = new Map();
  private static mappingsState: Partial<MappingsState> = {};
  private static currentStep: number = 1;
  private static evaluationMonth: string = getCurrentMonthInTimeZone();
  private static selectedJobs: string[] = [];
  private static lastReconciliation: JobReconciliationSummary | null = null;
  private static activeSourceInfo: SavedProjectSourceInfo | null = null;
  private static calculations: Record<string, JobCalculationResult> = {};
  private static reviewItems: Record<string, ReviewItem> = {};
  private static outputReport: OutputValidationReport | null = null;
  private static outputBytes: Uint8Array | null = null;
  private static outputFileName: string = 'EIL_Manhour_Audit_Output.xlsx';

  public static getWorkbooksState(): WorkbooksState {
    return { ...this.workbooksState };
  }

  private static createInitialMapping(type: WorkbookType): WorkbookMappingConfig {
    const wb = this.workbooksState[type];
    if (wb && wb.sheets.length > 0) {
      const activeSheet = wb.sheets.find((s) => s.name === wb.activeSheet) || wb.sheets[0];
      return ExcelService.generateDefaultMapping(type, activeSheet);
    }
    return {
      workbookType: type,
      selectedSheet: '',
      fields: [],
      isValid: false,
      validationErrors: ['Workbook not uploaded.'],
      validationWarnings: [],
    };
  }

  public static getMappingsState(): MappingsState {
    if (!this.mappingsState.excel1 || !this.mappingsState.excel1.selectedSheet) {
      this.mappingsState.excel1 = this.createInitialMapping('excel1');
    }
    if (!this.mappingsState.excel2 || !this.mappingsState.excel2.selectedSheet) {
      this.mappingsState.excel2 = this.createInitialMapping('excel2');
    }
    if (!this.mappingsState.excel3 || !this.mappingsState.excel3.selectedSheet) {
      this.mappingsState.excel3 = this.createInitialMapping('excel3');
    }
    return {
      excel1: this.mappingsState.excel1,
      excel2: this.mappingsState.excel2,
      excel3: this.mappingsState.excel3,
    };
  }

  public static saveUploadedWorkbook(
    type: WorkbookType,
    originalName: string,
    bytes: Uint8Array
  ): WorkbookMetadata {
    this.rawBuffers.set(type, bytes);
    const metadata = ExcelService.parseWorkbookBuffer(bytes, originalName, type);
    this.workbooksState[type] = metadata;

    if (metadata.sheets.length > 0) {
      const activeSheet =
        metadata.sheets.find((s) => s.name === metadata.activeSheet) || metadata.sheets[0];
      this.mappingsState[type] = ExcelService.generateDefaultMapping(type, activeSheet);
    } else {
      delete this.mappingsState[type];
    }

    // Invalidate downstream state when a source workbook is uploaded or replaced
    this.lastReconciliation = null;
    this.activeSourceInfo = buildProjectSourceInfo(this.workbooksState, this.mappingsState);
    this.calculations = {};
    this.reviewItems = {};
    this.outputReport = null;
    this.outputBytes = null;
    this.selectedJobs = [];
    this.currentStep = 1;

    return metadata;
  }

  public static deleteWorkbook(type: WorkbookType): void {
    this.workbooksState[type] = null;
    this.rawBuffers.delete(type);
    delete this.mappingsState[type];
    this.lastReconciliation = null;
    this.activeSourceInfo = buildProjectSourceInfo(this.workbooksState, this.mappingsState);
    this.calculations = {};
    this.reviewItems = {};
    this.outputReport = null;
    this.outputBytes = null;
    this.selectedJobs = [];
    this.currentStep = 1;
  }

  public static resetAllWorkbooks(): void {
    this.workbooksState = { excel1: null, excel2: null, excel3: null };
    this.rawBuffers.clear();
    this.mappingsState = {};
    this.currentStep = 1;
    this.selectedJobs = [];
    this.lastReconciliation = null;
    this.activeSourceInfo = null;
    this.calculations = {};
    this.reviewItems = {};
    this.outputReport = null;
    this.outputBytes = null;
  }

  public static updateMapping(
    type: WorkbookType,
    selectedSheet: string,
    fields: any[]
  ): MappingsState {
    const wb = this.workbooksState[type];
    const sheet = wb?.sheets.find((s) => s.name === selectedSheet) || wb?.sheets[0];
    const headers = sheet?.headers || [];
    const { isValid, errors, warnings } = ExcelService.validateMappingConfig(
      type,
      selectedSheet,
      fields,
      headers
    );

    this.mappingsState[type] = {
      workbookType: type,
      selectedSheet,
      fields,
      isValid,
      validationErrors: errors,
      validationWarnings: warnings,
    };

    this.lastReconciliation = null;
    this.activeSourceInfo = buildProjectSourceInfo(this.workbooksState, this.mappingsState);
    this.calculations = {};
    this.reviewItems = {};
    this.outputReport = null;
    this.outputBytes = null;

    return this.getMappingsState();
  }

  public static validateMappings(): { isValid: boolean; errors: string[]; warnings: string[] } {
    const mappings = this.getMappingsState();
    const errors: string[] = [];
    const warnings: string[] = [];

    if (!this.workbooksState.excel1 && !this.workbooksState.excel2) {
      errors.push('Upload at least one source file (Consolidated Report or Call Logs).');
    }

    (['excel1', 'excel2', 'excel3'] as WorkbookType[]).forEach((type) => {
      if (!this.workbooksState[type]) return;
      const m = mappings[type];
      if (!m) {
        errors.push(`${type.toUpperCase()} mapping is missing.`);
      } else if (!m.isValid) {
        m.validationErrors.forEach((e) => errors.push(`${type.toUpperCase()}: ${e}`));
      }
    });

    return { isValid: errors.length === 0, errors, warnings };
  }

  public static reconcileJobs(evaluationMonth?: string): JobReconciliationSummary {
    const evalMonth = evaluationMonth || this.evaluationMonth || getCurrentMonthInTimeZone();
    if (evaluationMonth) {
      this.evaluationMonth = evaluationMonth;
    }

    const buf1 = this.rawBuffers.get('excel1') || null;
    const buf2 = this.rawBuffers.get('excel2') || null;
    const buf3 = this.rawBuffers.get('excel3') || null;
    const mappings = this.getMappingsState();

    if (!buf1 && !buf2) {
      throw new Error('Upload at least one source file (Consolidated Report or Call Logs) to continue.');
    }

    const summary = ExcelService.reconcileJobs(
      buf1,
      buf1 ? mappings.excel1 : null,
      buf2,
      buf2 ? mappings.excel2 : null,
      buf3,
      buf3 ? mappings.excel3 : null,
      evalMonth
    );

    const validSet = new Set(summary.jobs.map((j) => j.jobNumber));
    this.selectedJobs = this.selectedJobs.filter((j) => validSet.has(j));
    this.lastReconciliation = summary;
    this.activeSourceInfo = buildProjectSourceInfo(this.workbooksState, mappings);
    return summary;
  }

  public static runRuleAnalysis(
    selectedJobNumbers: string[],
    evaluationMonth?: string
  ): Record<string, JobCalculationResult> {
    if (evaluationMonth) {
      this.evaluationMonth = evaluationMonth;
    }

    const buf1 = this.rawBuffers.get('excel1') || null;
    const buf2 = this.rawBuffers.get('excel2') || null;
    const buf3 = this.rawBuffers.get('excel3') || null;
    const mappings = this.getMappingsState();

    if (!buf1 && !buf2) {
      throw new Error('Upload at least one source file (Consolidated Report or Call Logs) before calculating.');
    }

    const summary = this.reconcileJobs(this.evaluationMonth);
    const validUniverseJobs = new Set(summary.jobs.map((j) => j.jobNumber));

    this.selectedJobs = Array.from(
      new Set(
        (selectedJobNumbers || [])
          .filter((j) => j && typeof j === 'string' && isValidJobNumber(j))
          .map((j) => normalizeJobNumber(j))
          .filter((j) => validUniverseJobs.has(j))
      )
    );

    if (this.selectedJobs.length === 0) {
      this.calculations = {};
      this.reviewItems = {};
      this.outputReport = null;
      this.outputBytes = null;
      throw new Error('Select at least one job number before calculating manhours.');
    }

    const emptyMap = (workbookType: WorkbookType) => ({
      workbookType,
      selectedSheet: '',
      fields: [],
      isValid: true,
      validationErrors: [],
      validationWarnings: [],
    });

    const map1 = buf1 && mappings.excel1 ? mappings.excel1 : emptyMap('excel1');
    const map2 = buf2 && mappings.excel2 ? mappings.excel2 : emptyMap('excel2');
    const map3 = buf3 && mappings.excel3 ? mappings.excel3 : emptyMap('excel3');

    const data1 = buf1 && map1.selectedSheet ? ExcelService.extractSheetRows(buf1, map1.selectedSheet) : { headers: [], rows: [] };
    const data2 = buf2 && map2.selectedSheet ? ExcelService.extractSheetRows(buf2, map2.selectedSheet) : { headers: [], rows: [] };
    const data3 = buf3 && map3.selectedSheet ? ExcelService.extractSheetRows(buf3, map3.selectedSheet) : { headers: [], rows: [] };

    const results: Record<string, JobCalculationResult> = {};
    const reviewItems: Record<string, ReviewItem> = {};

    for (const jn of this.selectedJobs) {
      if (!jn || !isValidJobNumber(jn)) continue;
      const existingReview = this.reviewItems[jn];
      const existingMtg = existingReview?.overriddenFields?.meeting ?? existingReview?.meeting ?? 0;

      const calc = ExcelService.analyzeJob(
        jn,
        this.evaluationMonth,
        data1.rows,
        map1,
        data2.rows,
        map2,
        data3.rows,
        map3,
        existingMtg,
        data1.headers,
        data2.headers,
        data3.headers
      );
      results[jn] = calc;

      const existingAssignedWh =
        existingReview?.assignedWh !== undefined && existingReview?.assignedWh !== null && !Number.isNaN(Number(existingReview.assignedWh))
          ? Math.round(Number(existingReview.assignedWh) * 100) / 100
          : null;
      const existingShortfall =
        existingAssignedWh !== null
          ? Math.round((existingAssignedWh - (Number(calc.total) || 0)) * 100) / 100
          : null;

      reviewItems[jn] = {
        jobNumber: calc.jobNumber,
        foiNumber: calc.foiNumber,
        foiConflict: calc.foiConflict,
        origin: calc.origin,
        fd: calc.fd,
        runningOrders: calc.runningOrders,
        ocsDone: calc.ocsDone,
        expediting: calc.expediting,
        inspection: calc.inspection,
        others: calc.others,
        meeting: calc.meeting,
        total: calc.total,
        assignedWh: existingAssignedWh,
        shortfall: existingShortfall,
        approvalStatus:
          calc.status === 'BLOCKED' ? 'BLOCKED' : existingReview?.approvalStatus || 'APPROVED',
        warnings: calc.warnings,
        errors: calc.errors,
        isOverridden: existingReview?.isOverridden || false,
        overriddenFields: existingReview?.overriddenFields || {},
        auditNotes: existingReview?.auditNotes || '',
        lineage: calc.lineage,
        sourceOrdersExcel1: calc.sourceOrdersExcel1,
        sourceCallsExcel2: calc.sourceCallsExcel2,
        warningAuditDetails: calc.warningAuditDetails,
      };
    }

    this.calculations = results;
    this.reviewItems = reviewItems;
    return results;
  }

  public static getReviewItems(): Record<string, ReviewItem> {
    return { ...this.reviewItems };
  }

  public static updateReviewItem(
    jobNumber: string,
    updates: Partial<ReviewItem>
  ): ReviewItem {
    const current = this.reviewItems[jobNumber];
    if (!current) throw new Error(`Job "${jobNumber}" not found in active review items.`);

    const updated = { ...current, ...updates };
    if (
      (updates.runningOrders !== undefined || updates.ocsDone !== undefined) &&
      updates.expediting === undefined &&
      !updated.overriddenFields?.expediting
    ) {
      updated.expediting =
        2 * ((Number(updated.runningOrders) || 0) + (Number(updated.ocsDone) || 0));
    }

    updated.total = ExcelService.calculateTotal({
      expediting: updated.expediting,
      inspection: updated.inspection,
      others: updated.others,
      meeting: updated.meeting,
    });

    if ('assignedWh' in updates) {
      const rawAwh = updates.assignedWh as unknown;
      if (rawAwh === null || rawAwh === undefined || rawAwh === '') {
        updated.assignedWh = null;
      } else {
        const parsedAwh = Number(rawAwh);
        updated.assignedWh =
          !Number.isNaN(parsedAwh) && parsedAwh >= 0 ? Math.round(parsedAwh * 100) / 100 : null;
      }
    }
    updated.shortfall =
      updated.assignedWh !== null && updated.assignedWh !== undefined && !Number.isNaN(Number(updated.assignedWh))
        ? Math.round((Number(updated.assignedWh) - (Number(updated.total) || 0)) * 100) / 100
        : null;

    this.reviewItems[jobNumber] = updated;
    return updated;
  }

  public static approveAllReviews(): Record<string, ReviewItem> {
    for (const item of Object.values(this.reviewItems)) {
      if (item.approvalStatus !== 'BLOCKED') {
        item.approvalStatus = 'APPROVED';
      }
    }
    return { ...this.reviewItems };
  }

  public static unapproveAllReviews(): Record<string, ReviewItem> {
    for (const item of Object.values(this.reviewItems)) {
      if (item.approvalStatus !== 'BLOCKED') {
        item.approvalStatus = 'PENDING';
      }
    }
    return { ...this.reviewItems };
  }

  public static deleteAllReviews(): Record<string, ReviewItem> {
    this.reviewItems = {};
    this.calculations = {};
    this.selectedJobs = [];
    this.outputBytes = null;
    this.outputReport = null;
    return {};
  }

  public static deleteReviewItem(jobNumber: string): Record<string, ReviewItem> {
    if (!jobNumber || typeof jobNumber !== 'string' || !jobNumber.trim()) {
      return { ...this.reviewItems };
    }
    const rawTrimmed = jobNumber.trim();
    const norm = isValidJobNumber(rawTrimmed)
      ? normalizeJobNumber(rawTrimmed)
      : rawTrimmed.toUpperCase();

    delete this.reviewItems[jobNumber];
    delete this.reviewItems[rawTrimmed];
    delete this.reviewItems[norm];

    delete this.calculations[jobNumber];
    delete this.calculations[rawTrimmed];
    delete this.calculations[norm];

    this.selectedJobs = this.selectedJobs.filter((j) => {
      if (!j || !j.trim()) return false;
      const jTrimmed = j.trim();
      const jNorm = isValidJobNumber(jTrimmed)
        ? normalizeJobNumber(jTrimmed)
        : jTrimmed.toUpperCase();
      return j !== jobNumber && j !== rawTrimmed && j !== norm && jNorm !== norm;
    });

    this.outputBytes = null;
    this.outputReport = null;
    return { ...this.reviewItems };
  }

  public static async generateOutput(): Promise<OutputValidationReport> {
    const buf3 = this.rawBuffers.get('excel3') || null;
    const mappings = this.getMappingsState();

    if (this.selectedJobs.length === 0) {
      throw new Error('No job numbers are selected. Select at least one job first.');
    }

    const { buffer, report } = await ExcelService.generateOutputWorkbook(
      buf3,
      buf3 ? mappings.excel3 : null,
      this.reviewItems,
      this.evaluationMonth,
      this.selectedJobs,
      this.listProjects()
    );

    const outFileName = `EIL_Manhour_Audit_Output_${this.evaluationMonth}_${Date.now()}.xlsx`;
    this.outputBytes = buffer;
    this.outputFileName = outFileName;

    const selectedSet = new Set(this.selectedJobs.map((j) => normalizeJobNumber(j)));
    const reviewItemsList = Object.values(this.reviewItems).filter((i) =>
      selectedSet.has(normalizeJobNumber(i.jobNumber))
    );
    const approvedList = reviewItemsList.filter((i) => i.approvalStatus === 'APPROVED');
    const totalManhours = approvedList.reduce((sum, i) => sum + (i.total || 0), 0);
    const manualOverrides = reviewItemsList.filter((i) => i.isOverridden).length;

    const outMeta: GeneratedOutputMetadata = {
      fileName: outFileName,
      pathOrArtifactId: `local://${outFileName}`,
      generatedAt: new Date().toISOString(),
      jobCount: report.totalJobsUpdated || reviewItemsList.length,
      totalManhours,
      verifiedSampleJobs: report.generatedOutput?.verifiedSampleJobs || [],
    };

    const reportMeta: ReportMetadata = {
      fileName: outFileName,
      generatedAt: outMeta.generatedAt,
      evaluationMonth: this.evaluationMonth,
      totalJobs: reviewItemsList.length,
      populatedJobs: report.totalJobsUpdated || reviewItemsList.length,
      unmatchedTemplateRows: report.unmatchedJobsCount || 0,
      manualOverrides,
      totalManhours,
      status: report.status,
    };

    const fileMeta: OutputFileMetadata = {
      fileName: outFileName,
      artifactId: `local://${outFileName}`,
      downloadUrl: '',
      fileSizeBytes: buffer.byteLength,
      generatedAt: outMeta.generatedAt,
    };

    report.generatedOutput = outMeta;
    report.reportMetadata = reportMeta;
    report.outputFile = fileMeta;
    report.evaluationMonth = this.evaluationMonth;
    this.outputReport = report;
    return report;
  }

  public static downloadOutputBlob(): { blob: Blob; fileName: string } {
    if (!this.outputBytes || this.outputBytes.byteLength === 0) {
      throw new Error('Output workbook is not available. Click "Generate Output" first.');
    }
    const blob = new Blob([toArrayBufferCopy(this.outputBytes)], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    return { blob, fileName: this.outputFileName };
  }

  public static getSessionState() {
    return {
      workbooks: this.getWorkbooksState(),
      mappings: this.getMappingsState(),
      reconciliation: this.lastReconciliation,
      sourceInfo: this.activeSourceInfo,
      currentStep: this.currentStep,
      evaluationMonth: this.evaluationMonth,
      selectedJobs: [...this.selectedJobs],
      calculations: { ...this.calculations },
      reviewItems: { ...this.reviewItems },
      outputReport: this.outputReport,
    };
  }

  public static syncWorkflowStep(step?: number, evaluationMonth?: string): void {
    if (typeof step === 'number') this.currentStep = step;
    if (evaluationMonth) this.evaluationMonth = evaluationMonth;
  }

  public static listProjects(): SavedProject[] {
    try {
      const raw = localStorage.getItem(PROJECTS_STORAGE_KEY);
      if (!raw) return [];
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  public static async saveProject(name: string, description?: string): Promise<SavedProject> {
    const reviewEntries = Object.values(this.reviewItems || {});
    if (reviewEntries.length === 0) {
      throw new Error('Open Step 3 (Review & Download) with calculated jobs before saving a project.');
    }

    const projects = this.listProjects();
    const now = new Date().toISOString();
    const projectId = `proj_${Date.now()}`;

    const clonedReviewItems: Record<string, ReviewItem> = JSON.parse(JSON.stringify(this.reviewItems));
    const reviewJobNumbers = Object.keys(clonedReviewItems);
    const activeSelectedJobs =
      this.selectedJobs.length > 0
        ? this.selectedJobs.filter((jn) => Boolean(clonedReviewItems[jn]))
        : reviewJobNumbers;
    const finalSelectedJobs = activeSelectedJobs.length > 0 ? activeSelectedJobs : reviewJobNumbers;

    let totalManhours = 0;
    let totalAssignedWh = 0;
    let totalShortfall = 0;
    let hasAnyAssigned = false;

    for (const item of Object.values(clonedReviewItems)) {
      totalManhours += Number(item.total) || 0;
      if (item.assignedWh !== null && item.assignedWh !== undefined && !Number.isNaN(Number(item.assignedWh))) {
        const awh = Math.round(Number(item.assignedWh) * 100) / 100;
        const sf = Math.round((awh - (Number(item.total) || 0)) * 100) / 100;
        item.assignedWh = awh;
        item.shortfall = sf;
        totalAssignedWh += awh;
        totalShortfall += sf;
        hasAnyAssigned = true;
      } else {
        item.assignedWh = null;
        item.shortfall = null;
      }
    }

    let reconciliationSnapshot: JobReconciliationSummary | null = this.lastReconciliation
      ? JSON.parse(JSON.stringify(this.lastReconciliation))
      : null;

    if (!reconciliationSnapshot && (this.rawBuffers.has('excel1') || this.rawBuffers.has('excel2'))) {
      try {
        reconciliationSnapshot = JSON.parse(JSON.stringify(this.reconcileJobs(this.evaluationMonth)));
      } catch {
        // fallback below
      }
    }

    if (!reconciliationSnapshot) {
      const synthesizedJobs = Object.values(clonedReviewItems)
        .sort((a, b) => a.jobNumber.localeCompare(b.jobNumber))
        .map((item) => {
          const e1Rows = item.sourceOrdersExcel1?.length || 0;
          const e2Rows = item.sourceCallsExcel2?.length || 0;
          const e2Elig = (item.sourceCallsExcel2 || []).filter((c) => c.eligibility === 'Eligible').length;
          const in1 = e1Rows > 0 || item.origin === 'Consolidated Report' || item.origin === 'Both';
          const in2 = e2Rows > 0 || item.origin === 'PM Call Logs' || item.origin === 'Both';
          const origin: 'Consolidated Report' | 'PM Call Logs' | 'Both' =
            in1 && in2 ? 'Both' : in1 ? 'Consolidated Report' : 'PM Call Logs';
          return {
            jobNumber: item.jobNumber,
            foiNumber: item.foiNumber,
            inExcel1: in1,
            inExcel2: in2,
            inExcel3: false,
            excel1RowCount: e1Rows,
            excel2RowCount: e2Rows,
            excel2EligibleRowCount: e2Elig,
            origin,
            excel2EligibilityStatus: in2
              ? ((e2Elig > 0 ? 'Eligible in Month' : 'No Eligible Calls') as 'Eligible in Month' | 'No Eligible Calls')
              : ('N/A' as const),
            matchStatus: (in1 && in2 ? 'MISSING_EXCEL3' : in1 ? 'MISSING_EXCEL2' : 'MISSING_EXCEL1') as
              | 'MISSING_EXCEL3'
              | 'MISSING_EXCEL2'
              | 'MISSING_EXCEL1',
            selected: true,
          };
        });
      reconciliationSnapshot = {
        totalJobs: synthesizedJobs.length,
        matchedAll: 0,
        excel1Count: synthesizedJobs.filter((j) => j.inExcel1).length,
        excel2OnlyCount: synthesizedJobs.filter((j) => !j.inExcel1 && j.inExcel2).length,
        missingExcel1: synthesizedJobs.filter((j) => !j.inExcel1).length,
        missingExcel2: synthesizedJobs.filter((j) => !j.inExcel2).length,
        missingExcel3: synthesizedJobs.length,
        excel3Only: 0,
        jobs: synthesizedJobs,
      };
    } else {
      const selSet = new Set(finalSelectedJobs);
      reconciliationSnapshot.jobs = reconciliationSnapshot.jobs.map((j) => ({
        ...j,
        selected: selSet.has(j.jobNumber),
      }));
    }

    const clonedWorkbooks: WorkbooksState = JSON.parse(JSON.stringify(this.workbooksState));
    const clonedMappings: MappingsState = JSON.parse(JSON.stringify(this.getMappingsState()));
    const hasActiveWorkbooks = Boolean(clonedWorkbooks.excel1 || clonedWorkbooks.excel2 || clonedWorkbooks.excel3);
    const sourceInfo: SavedProjectSourceInfo | null = hasActiveWorkbooks
      ? buildProjectSourceInfo(clonedWorkbooks, clonedMappings)
      : this.activeSourceInfo
      ? JSON.parse(JSON.stringify(this.activeSourceInfo))
      : null;

    // Persist uploaded Excel binaries to IndexedDB for Step 2 re-selection & recalculation
    const bundle: ProjectBufferBundle = {};
    const b1 = this.rawBuffers.get('excel1');
    const b2 = this.rawBuffers.get('excel2');
    const b3 = this.rawBuffers.get('excel3');
    if (b1) bundle.excel1 = toArrayBufferCopy(b1);
    if (b2) bundle.excel2 = toArrayBufferCopy(b2);
    if (b3) bundle.excel3 = toArrayBufferCopy(b3);
    if (bundle.excel1 || bundle.excel2 || bundle.excel3) {
      await saveProjectBuffersIdb(projectId, bundle);
    }

    const project: SavedProject = {
      id: projectId,
      name: name.trim(),
      description: description?.trim() || '',
      savedAt: now,
      createdAt: now,
      updatedAt: now,
      snapshotType: 'STEP2_AND_STEP3',
      currentStep: 3,
      evaluationMonth: this.evaluationMonth,
      jobCount: reviewJobNumbers.length,
      totalManhours: Math.round(totalManhours * 100) / 100,
      totalAssignedWh: hasAnyAssigned ? Math.round(totalAssignedWh * 100) / 100 : null,
      totalShortfall: hasAnyAssigned ? Math.round(totalShortfall * 100) / 100 : null,
      workbooksState: clonedWorkbooks,
      mappingsState: clonedMappings,
      reconciliation: reconciliationSnapshot,
      sourceInfo,
      selectedJobs: finalSelectedJobs,
      calculations: JSON.parse(JSON.stringify(this.calculations || {})),
      reviewItems: clonedReviewItems,
      outputReport: this.outputReport,
    };

    projects.unshift(project);
    try {
      localStorage.setItem(PROJECTS_STORAGE_KEY, JSON.stringify(projects));
    } catch (e) {
      console.warn('Could not persist local project metadata:', e);
    }
    return project;
  }

  public static async renameProject(id: string, newName: string): Promise<SavedProject | null> {
    const trimmed = typeof newName === 'string' ? newName.trim() : '';
    if (!trimmed) {
      throw new Error('Project name cannot be empty.');
    }
    const projects = this.listProjects();
    const idx = projects.findIndex((p) => p.id === id);
    if (idx === -1) return null;

    projects[idx] = {
      ...projects[idx],
      name: trimmed,
      updatedAt: new Date().toISOString(),
    };
    try {
      localStorage.setItem(PROJECTS_STORAGE_KEY, JSON.stringify(projects));
    } catch (e) {
      console.warn('Could not persist renamed project metadata:', e);
    }
    return projects[idx];
  }

  public static async loadProject(id: string): Promise<SavedProject | null> {
    const projects = this.listProjects();
    const project = projects.find((p) => p.id === id);
    if (!project) return null;

    this.resetAllWorkbooks();
    const isLegacyReviewOnly = project.snapshotType === 'REVIEW_ONLY';
    if (!isLegacyReviewOnly && project.workbooksState) {
      this.workbooksState = JSON.parse(JSON.stringify(project.workbooksState));
    }
    if (!isLegacyReviewOnly && project.mappingsState) {
      this.mappingsState = JSON.parse(JSON.stringify(project.mappingsState));
    }
    if (project.evaluationMonth) this.evaluationMonth = project.evaluationMonth;

    if (project.reviewItems) {
      const cloned: Record<string, ReviewItem> = JSON.parse(JSON.stringify(project.reviewItems));
      for (const item of Object.values(cloned)) {
        if (item.assignedWh !== null && item.assignedWh !== undefined && !Number.isNaN(Number(item.assignedWh))) {
          item.assignedWh = Math.round(Number(item.assignedWh) * 100) / 100;
          item.shortfall = Math.round((item.assignedWh - (Number(item.total) || 0)) * 100) / 100;
        } else {
          item.assignedWh = null;
          item.shortfall = null;
        }
      }
      this.reviewItems = cloned;
    }

    const reviewKeys = Object.keys(this.reviewItems);
    if (project.selectedJobs && project.selectedJobs.length > 0) {
      this.selectedJobs = [...project.selectedJobs];
    } else if (reviewKeys.length > 0) {
      this.selectedJobs = reviewKeys;
    }

    if (project.calculations) {
      this.calculations = JSON.parse(JSON.stringify(project.calculations));
    }
    if (project.outputReport) this.outputReport = project.outputReport;
    if (project.reconciliation) {
      this.lastReconciliation = JSON.parse(JSON.stringify(project.reconciliation));
    }
    if (project.sourceInfo) {
      this.activeSourceInfo = JSON.parse(JSON.stringify(project.sourceInfo));
    } else if (!isLegacyReviewOnly && (this.workbooksState.excel1 || this.workbooksState.excel2 || this.workbooksState.excel3)) {
      this.activeSourceInfo = buildProjectSourceInfo(this.workbooksState, this.mappingsState);
    }

    if (!isLegacyReviewOnly) {
      const bundle = await loadProjectBuffersIdb(id);
      if (bundle) {
        (['excel1', 'excel2', 'excel3'] as WorkbookType[]).forEach((type) => {
          if (bundle[type]) {
            this.rawBuffers.set(type, new Uint8Array(bundle[type]!));
          }
        });
      }
    }

    if (!this.lastReconciliation && (this.rawBuffers.has('excel1') || this.rawBuffers.has('excel2'))) {
      try {
        this.lastReconciliation = this.reconcileJobs(this.evaluationMonth);
      } catch {
        // leave null
      }
    }

    const hasSource = Boolean(this.workbooksState.excel1 || this.workbooksState.excel2);
    this.currentStep = reviewKeys.length > 0 ? 3 : hasSource ? 2 : (project.currentStep || 1);

    return project;
  }

  public static async exportShortfallReportBlob(params: {
    mode: RollupPeriodMode;
    year: number;
    quarter?: QuarterNumber;
    monthProjectOverrides?: Record<string, string | null>;
    projects?: SavedProject[];
  }): Promise<{ blob: Blob; fileName: string }> {
    const projects = params.projects ?? this.listProjects();
    const rollup = computeShortfallRollup({
      mode: params.mode,
      year: params.year,
      quarter: params.quarter,
      projects,
      monthProjectOverrides: params.monthProjectOverrides,
    });
    const { buffer, fileName } = await ExcelService.generateShortfallRollupWorkbook(rollup);
    const blob = new Blob([toArrayBufferCopy(buffer)], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    return { blob, fileName };
  }

  public static async deleteProject(id: string): Promise<void> {
    const projects = this.listProjects().filter((p) => p.id !== id);
    try {
      localStorage.setItem(PROJECTS_STORAGE_KEY, JSON.stringify(projects));
    } catch {
      // ignore
    }
    await deleteProjectBuffersIdb(id);
  }

  public static validateDate(dateVal: any, evaluationMonth: string) {
    const parsed = EilDateParser.parse(dateVal);
    let inOcsWindow = false;
    let ocsWindow = null;
    if (evaluationMonth) {
      ocsWindow = EilDateParser.getOcsEligibilityWindow(evaluationMonth);
      inOcsWindow = EilDateParser.isDateInOcsWindow(dateVal, evaluationMonth);
    }
    return { parsed, inOcsWindow, ocsWindow };
  }
}
