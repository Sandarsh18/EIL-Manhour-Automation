import express from 'express';
import path from 'path';
import multer from 'multer';
import { createServer as createViteServer } from 'vite';
import { ProjectStorage } from './server/storage.ts';
import { WorkbookType, RollupPeriodMode, QuarterNumber } from './server/types.ts';
import { EilDateParser } from './server/dateParser.ts';
import { ExcelService } from './server/excelService.ts';
import { computeShortfallRollup } from './server/shortfallRollup.ts';

const app = express();
const PORT = 3000;

// Multer in-memory storage for handling Excel uploads (max 50MB)
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 50 * 1024 * 1024 },
  fileFilter: (_req, file, cb) => {
    const ext = path.extname(file.originalname).toLowerCase();
    if (ext === '.xlsx' || ext === '.xls' || ext === '.xlsm') {
      cb(null, true);
    } else {
      cb(new Error('Only Excel workbooks (.xlsx, .xls, .xlsm) are accepted'));
    }
  },
});

app.use(express.json({ limit: '60mb' }));

// Initialize persistent storage directory
ProjectStorage.init();

// =================================================================
// API ROUTES (Mounted strictly BEFORE Vite / static fallback)
// =================================================================

// 1. Health check
app.get('/api/health', (_req, res) => {
  res.json({
    status: 'ok',
    service: 'EIL Manhour Automation & Audit Server',
    time: new Date().toISOString(),
  });
});

// 2. Workbooks endpoints
app.get('/api/workbooks', (_req, res) => {
  const state = ProjectStorage.getWorkbooksState();
  res.json({ success: true, data: state });
});

app.post('/api/workbooks/upload/:workbookType', (req, res) => {
  const workbookType = req.params.workbookType as WorkbookType;
  if (!['excel1', 'excel2', 'excel3'].includes(workbookType)) {
    return res.status(400).json({
      success: false,
      error: `Invalid workbook type: "${workbookType}". Must be excel1, excel2, or excel3.`,
    });
  }

  upload.single('file')(req, res, (uploadErr: any) => {
    if (uploadErr) {
      return res.status(400).json({
        success: false,
        error: uploadErr.message || 'Invalid file upload. Please select an Excel workbook (.xlsx, .xls, .xlsm).',
      });
    }

    if (!req.file) {
      return res.status(400).json({
        success: false,
        error: 'No file uploaded. Please select an Excel workbook (.xlsx, .xls).',
      });
    }

    try {
      const metadata = ProjectStorage.saveUploadedWorkbook(
        workbookType,
        req.file.originalname,
        req.file.buffer
      );
      return res.json({ success: true, data: metadata });
    } catch (err: any) {
      console.error(`Upload error for ${workbookType}:`, err);
      return res.status(500).json({
        success: false,
        error: `Failed to process ${workbookType}: ${err.message || err}`,
      });
    }
  });
});

app.post('/api/workbooks/upload-json/:workbookType', (req, res) => {
  const workbookType = req.params.workbookType as WorkbookType;
  if (!['excel1', 'excel2', 'excel3'].includes(workbookType)) {
    return res.status(400).json({
      success: false,
      error: `Invalid workbook type: "${workbookType}". Must be excel1, excel2, or excel3.`,
    });
  }

  const { fileName, base64Data } = req.body || {};
  if (!fileName || !base64Data || typeof base64Data !== 'string') {
    return res.status(400).json({
      success: false,
      error: 'fileName and base64Data are required.',
    });
  }

  try {
    const buffer = Buffer.from(base64Data, 'base64');
    const metadata = ProjectStorage.saveUploadedWorkbook(workbookType, String(fileName), buffer);
    return res.json({ success: true, data: metadata });
  } catch (err: any) {
    console.error(`JSON upload error for ${workbookType}:`, err);
    return res.status(500).json({
      success: false,
      error: `Failed to process ${workbookType}: ${err.message || err}`,
    });
  }
});

app.delete('/api/workbooks/:workbookType', (req, res) => {
  const workbookType = req.params.workbookType as WorkbookType;
  if (!['excel1', 'excel2', 'excel3'].includes(workbookType)) {
    return res.status(400).json({ success: false, error: 'Invalid workbook type' });
  }
  ProjectStorage.deleteWorkbook(workbookType);
  return res.json({ success: true, message: `${workbookType} cleared` });
});

app.post('/api/workbooks/reset', (_req, res) => {
  ProjectStorage.resetAllWorkbooks();
  return res.json({
    success: true,
    data: ProjectStorage.getSessionState(),
    message: 'All active workbooks reset',
  });
});

// 3. Step 2 Column Mappings Endpoints
app.get('/api/mappings', (_req, res) => {
  const mappings = ProjectStorage.getMappingsState();
  res.json({ success: true, data: mappings });
});

app.post('/api/mappings/validate', (_req, res) => {
  const workbooks = ProjectStorage.getWorkbooksState();
  const mappings = ProjectStorage.getMappingsState();
  const errors: string[] = [];
  const warnings: string[] = [];

  if (!workbooks.excel1 && !workbooks.excel2) {
    errors.push('Upload at least one source file (Consolidated Report or Call Logs).');
  }

  (['excel1', 'excel2', 'excel3'] as WorkbookType[]).forEach((type) => {
    if (!workbooks[type]) return;
    const m = mappings[type];
    if (!m) {
      errors.push(`${type.toUpperCase()} mapping is missing.`);
    } else if (!m.isValid) {
      m.validationErrors.forEach((e) => errors.push(`${type.toUpperCase()}: ${e}`));
    }
  });

  res.json({
    success: true,
    data: {
      isValid: errors.length === 0,
      errors,
      warnings,
    },
  });
});

app.post('/api/mappings/:workbookType', (req, res) => {
  const workbookType = req.params.workbookType as WorkbookType;
  if (!['excel1', 'excel2', 'excel3'].includes(workbookType)) {
    return res.status(400).json({ success: false, error: 'Invalid workbook type' });
  }

  const { selectedSheet, fields } = req.body;
  if (!selectedSheet || !Array.isArray(fields)) {
    return res.status(400).json({
      success: false,
      error: 'selectedSheet and fields array are required.',
    });
  }

  try {
    const updated = ProjectStorage.updateMapping(workbookType, selectedSheet, fields);
    res.json({ success: true, data: updated });
  } catch (err: any) {
    res.status(500).json({ success: false, error: err.message || err });
  }
});

// 4. Step 3 Job Reconciliation Endpoint
app.get('/api/jobs/reconcile', (req, res) => {
  try {
    const evalMonth = (req.query.evaluationMonth as string) || undefined;
    const summary = ProjectStorage.reconcileJobs(evalMonth);
    res.json({ success: true, data: summary });
  } catch (err: any) {
    res.status(400).json({ success: false, error: err.message || err });
  }
});

// 5. Step 4 Rule Analysis Endpoint
app.post('/api/analysis/run', (req, res) => {
  const { selectedJobs, evaluationMonth } = req.body;
  if (evaluationMonth) {
    ProjectStorage.setEvaluationMonth(evaluationMonth);
  }

  try {
    const results = ProjectStorage.runRuleAnalysis(selectedJobs);
    res.json({ success: true, data: results });
  } catch (err: any) {
    res.status(400).json({ success: false, error: err.message || err });
  }
});

app.get('/api/analysis/results', (_req, res) => {
  const calculations = ProjectStorage.getCalculationResults();
  res.json({ success: true, data: calculations });
});

// 6. Step 5 Review & Approval Endpoints
app.get('/api/review', (_req, res) => {
  const items = ProjectStorage.getReviewItems();
  res.json({ success: true, data: items });
});

app.post('/api/review/approve-all', (_req, res) => {
  try {
    const updated = ProjectStorage.approveAllReviews();
    res.json({ success: true, data: updated });
  } catch (err: any) {
    res.status(500).json({ success: false, error: err.message || err });
  }
});

app.post('/api/review/unapprove-all', (_req, res) => {
  try {
    const updated = ProjectStorage.unapproveAllReviews();
    res.json({ success: true, data: updated });
  } catch (err: any) {
    res.status(500).json({ success: false, error: err.message || err });
  }
});

app.post('/api/review/delete-all', (_req, res) => {
  try {
    const updated = ProjectStorage.deleteAllReviews();
    res.json({ success: true, data: updated });
  } catch (err: any) {
    res.status(500).json({ success: false, error: err.message || err });
  }
});

app.delete('/api/review/:jobNumber', (req, res) => {
  const jobNumber = req.params.jobNumber;
  try {
    const updated = ProjectStorage.deleteReviewItem(jobNumber);
    res.json({ success: true, data: updated });
  } catch (err: any) {
    res.status(400).json({ success: false, error: err.message || err });
  }
});

app.post('/api/review/:jobNumber/delete', (req, res) => {
  const jobNumber = req.params.jobNumber;
  try {
    const updated = ProjectStorage.deleteReviewItem(jobNumber);
    res.json({ success: true, data: updated });
  } catch (err: any) {
    res.status(400).json({ success: false, error: err.message || err });
  }
});

app.post('/api/review/:jobNumber', (req, res) => {
  const jobNumber = req.params.jobNumber;
  try {
    const updated = ProjectStorage.updateReviewItem(jobNumber, req.body);
    res.json({ success: true, data: updated });
  } catch (err: any) {
    res.status(400).json({ success: false, error: err.message || err });
  }
});

// 7. Step 6 Output Generation & Download Endpoints
app.post('/api/output/generate', async (_req, res) => {
  try {
    const result = await ProjectStorage.generateOutput();
    res.json({
      success: true,
      data: result.report,
      report: result.report,
      reportMetadata: result.reportMetadata,
      outputFile: result.outputFile,
      generatedOutput: result.generatedOutput,
      fileName: result.outputFile.fileName,
      downloadUrl: result.outputFile.downloadUrl,
      artifactId: result.outputFile.artifactId,
    });
  } catch (err: any) {
    console.error('Output generation error:', err);
    res.status(500).json({
      success: false,
      error: {
        code: 'OUTPUT_GENERATION_FAILED',
        message: err.message || String(err),
      },
    });
  }
});

app.get('/api/output/download', (_req, res) => {
  const buffer = ProjectStorage.getOutputBuffer();
  if (!buffer) {
    return res.status(404).json({
      success: false,
      error: 'Output workbook is not available because generation failed.',
    });
  }

  const outMeta = ProjectStorage.getGeneratedOutput();
  const filename = outMeta?.fileName || 'EIL_Manhour_Audit_Output.xlsx';

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  res.setHeader('Cache-Control', 'no-cache, no-store, must-revalidate');
  res.setHeader('Pragma', 'no-cache');
  res.setHeader('Expires', '0');
  res.send(buffer);
});

// 8. Workflow Step State
app.get('/api/session/state', (_req, res) => {
  const state = ProjectStorage.getSessionState();
  res.json({ success: true, data: state });
});

app.post('/api/workflow/step', (req, res) => {
  const { step, evaluationMonth } = req.body;
  if (typeof step === 'number') {
    ProjectStorage.setWorkflowStep(step);
  }
  if (evaluationMonth) {
    ProjectStorage.setEvaluationMonth(evaluationMonth);
  }
  res.json({ success: true });
});

// 9. Project Persistence Endpoints
app.get('/api/projects', (_req, res) => {
  const projects = ProjectStorage.listProjects();
  res.json({ success: true, data: projects });
});

app.post('/api/projects/save', (req, res) => {
  const { name, description } = req.body;
  if (!name || typeof name !== 'string' || !name.trim()) {
    return res.status(400).json({ success: false, error: 'Project name is required' });
  }
  try {
    const project = ProjectStorage.saveProject(name.trim(), description);
    res.json({ success: true, data: project });
  } catch (e: any) {
    res.status(400).json({ success: false, error: e.message || 'Could not save project snapshot.' });
  }
});

app.patch('/api/projects/:id', (req, res) => {
  const { name } = req.body;
  if (!name || typeof name !== 'string' || !name.trim()) {
    return res.status(400).json({ success: false, error: 'Project name is required' });
  }
  try {
    const updated = ProjectStorage.renameProject(req.params.id, name.trim());
    if (!updated) {
      return res.status(404).json({ success: false, error: 'Project not found' });
    }
    res.json({ success: true, data: updated });
  } catch (e: any) {
    res.status(400).json({ success: false, error: e.message || 'Could not rename project.' });
  }
});

app.post('/api/projects/load/:id', (req, res) => {
  const project = ProjectStorage.loadProject(req.params.id);
  if (!project) {
    return res.status(404).json({ success: false, error: 'Project not found' });
  }
  res.json({ success: true, data: project });
});

app.delete('/api/projects/:id', (req, res) => {
  ProjectStorage.deleteProject(req.params.id);
  res.json({ success: true, message: 'Project deleted' });
});

// 9b. Quarterly & Yearly Shortfall Rollup Excel Export
app.post('/api/reports/shortfall/export', async (req, res) => {
  try {
    const mode: RollupPeriodMode = req.body?.mode === 'YEARLY' ? 'YEARLY' : 'QUARTERLY';
    const year = Number(req.body?.year) || new Date().getFullYear();
    const rawQ = Number(req.body?.quarter);
    const quarter: QuarterNumber = rawQ === 1 || rawQ === 2 || rawQ === 3 || rawQ === 4 ? rawQ : 1;
    const monthProjectOverrides =
      req.body?.monthProjectOverrides && typeof req.body.monthProjectOverrides === 'object'
        ? req.body.monthProjectOverrides
        : {};

    const includeActiveWorkspace = Boolean(req.body?.includeActiveWorkspace);
    let projects = ProjectStorage.listProjects();

    if (includeActiveWorkspace) {
      const session = ProjectStorage.getSessionState();
      const activeReviewItems = ProjectStorage.getReviewItems();
      const selectedSet =
        session.selectedJobs && session.selectedJobs.length > 0
          ? new Set(session.selectedJobs.map((j) => (j || '').trim().toUpperCase()).filter(Boolean))
          : null;
      const filteredActive: Record<string, any> = {};
      for (const [k, item] of Object.entries(activeReviewItems || {})) {
        if (!item || !item.jobNumber) continue;
        if (item.approvalStatus === 'BLOCKED' || item.approvalStatus === 'FLAGGED') continue;
        const norm = item.jobNumber.trim().toUpperCase();
        if (selectedSet && !selectedSet.has(norm)) continue;
        filteredActive[item.jobNumber.trim() || k] = item;
      }
      if (Object.keys(filteredActive).length > 0 && /^\d{4}-\d{2}$/.test(session.evaluationMonth || '')) {
        projects = [
          ...projects,
          {
            id: '__ACTIVE_LIVE__',
            name: 'Current Workspace (Live)',
            evaluationMonth: session.evaluationMonth,
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
            savedAt: '9999-12-31T23:59:59.999Z',
            snapshotType: 'STEP2_AND_STEP3',
            currentStep: 3,
            workbooksState: ProjectStorage.getWorkbooksState(),
            mappingsState: ProjectStorage.getMappingsState(),
            sourceInfo: session.sourceInfo || undefined,
            selectedJobs: Object.keys(filteredActive),
            calculations: {},
            reviewItems: filteredActive,
          },
        ];
      }
    }

    const rollup = computeShortfallRollup({
      mode,
      year,
      quarter,
      projects,
      monthProjectOverrides,
    });

    const { buffer, fileName } = await ExcelService.generateShortfallRollupWorkbook(rollup);
    const nodeBuffer = Buffer.from(buffer);

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
    res.setHeader('Cache-Control', 'no-cache, no-store, must-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    res.send(nodeBuffer);
  } catch (err: any) {
    console.error('Shortfall report export error:', err);
    res.status(500).json({
      success: false,
      error: err.message || 'Could not generate shortfall consolidation Excel workbook.',
    });
  }
});

// 10. Date parsing & OCS window check utility
app.post('/api/validate-date', (req, res) => {
  const { dateVal, evaluationMonth } = req.body;
  const parsed = EilDateParser.parse(dateVal);
  let inOcsWindow = false;
  let ocsWindow = null;

  if (evaluationMonth) {
    try {
      ocsWindow = EilDateParser.getOcsEligibilityWindow(evaluationMonth);
      inOcsWindow = EilDateParser.isDateInOcsWindow(dateVal, evaluationMonth);
    } catch (e: any) {
      return res.status(400).json({ success: false, error: e.message });
    }
  }

  res.json({
    success: true,
    data: {
      parsed,
      inOcsWindow,
      ocsWindow,
    },
  });
});

// =================================================================
// 11. CRITICAL: API 404 Catch-All & Global API Error Handler
// These guarantee that ANY unknown or errored /api/* request ALWAYS
// returns JSON and NEVER falls through to index.html / <!doctype>!
// =================================================================
app.all('/api/*', (req, res) => {
  res.status(404).json({
    success: false,
    error: `API endpoint not found: ${req.method} ${req.originalUrl}`,
    path: req.originalUrl,
  });
});

app.use('/api/*', (err: any, req: any, res: any, next: any) => {
  console.error('[API Server Error]', err);
  if (res.headersSent) return next(err);
  res.status(err.status || 500).json({
    success: false,
    error: err.message || 'An unexpected internal server error occurred',
    path: req.originalUrl,
  });
});

// =================================================================
// 12. VITE / STATIC CLIENT SERVING (Mounted AFTER API routes)
// =================================================================
async function startServer() {
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`[EIL Server] Running on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('[EIL Server] Failed to start:', err);
  process.exit(1);
});
