import React, { useEffect, useState } from 'react';
import {
  WorkbooksState,
  WorkbookType,
  SavedProject,
  MappingsState,
  JobReconciliationSummary,
  ReviewItem,
  ColumnMappingField,
} from './types/eil.ts';
import { EilApi } from './services/api.ts';
import { Header } from './components/Header.tsx';
import { Step1UploadView } from './components/Step1UploadView.tsx';
import { Step3JobSelectView } from './components/Step3JobSelectView.tsx';
import { Step3ReviewDownloadView } from './components/Step3ReviewDownloadView.tsx';
import { ColumnMappingDrawer } from './components/ColumnMappingDrawer.tsx';
import { SaveProjectModal, LoadProjectModal } from './components/ProjectModal.tsx';
import { getCurrentMonthInTimeZone, getLocalTimeZone } from './utils/timezoneMonth.ts';
import { AlertCircle, CheckCircle2 } from 'lucide-react';

const emptyMapping = (workbookType: WorkbookType) => ({
  workbookType,
  selectedSheet: '',
  fields: [],
  isValid: false,
  validationErrors: [],
  validationWarnings: [],
});

export default function App() {
  const detectedTimeZone = getLocalTimeZone();
  const currentTimezoneMonth = getCurrentMonthInTimeZone(detectedTimeZone);

  const [currentStep, setCurrentStep] = useState<number>(1);
  const [maxUnlockedStep, setMaxUnlockedStep] = useState<number>(1);
  const [evaluationMonth, setEvaluationMonth] = useState<string>(currentTimezoneMonth);

  const [workbooks, setWorkbooks] = useState<WorkbooksState>({
    excel1: null,
    excel2: null,
    excel3: null,
  });

  const [mappings, setMappings] = useState<MappingsState>({
    excel1: emptyMapping('excel1'),
    excel2: emptyMapping('excel2'),
    excel3: emptyMapping('excel3'),
  });

  const [reconciliation, setReconciliation] = useState<JobReconciliationSummary | null>(null);
  const [selectedJobs, setSelectedJobs] = useState<string[]>([]);
  const [reviewItems, setReviewItems] = useState<Record<string, ReviewItem>>({});

  const [projects, setProjects] = useState<SavedProject[]>([]);
  const [activeProject, setActiveProject] = useState<{
    id: string;
    name: string;
    savedAt: string;
  } | null>(null);
  const [isSaveModalOpen, setIsSaveModalOpen] = useState(false);
  const [isLoadModalOpen, setIsLoadModalOpen] = useState(false);
  const [isColumnsDrawerOpen, setIsColumnsDrawerOpen] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);

  const [toastMessage, setToastMessage] = useState<{
    type: 'success' | 'error';
    text: string;
  } | null>(null);

  useEffect(() => {
    loadInitialData();
  }, []);

  const showToast = (type: 'success' | 'error', text: string) => {
    setToastMessage({ type, text });
    setTimeout(() => {
      setToastMessage((prev) => (prev?.text === text ? null : prev));
    }, 3500);
  };

  const loadInitialData = async () => {
    try {
      const autoMonth = getCurrentMonthInTimeZone(detectedTimeZone);
      setEvaluationMonth(autoMonth);

      await EilApi.resetWorkbooks();
      await EilApi.syncWorkflowStep(1, autoMonth);

      setWorkbooks({ excel1: null, excel2: null, excel3: null });
      setReviewItems({});
      setReconciliation(null);
      setSelectedJobs([]);
      setCurrentStep(1);
      setMaxUnlockedStep(1);

      const session = await EilApi.getSessionState();
      if (session?.mappings) {
        setMappings(session.mappings);
      }

      const projList = await EilApi.listProjects();
      if (projList) setProjects(projList);
    } catch (err) {
      console.warn('Could not load initial state:', err);
    }
  };

  const hasValidSource = (wb: WorkbooksState) => {
    const hasOne = Boolean(wb.excel1 || wb.excel2);
    const uploaded = [wb.excel1, wb.excel2, wb.excel3].filter(Boolean);
    return hasOne && uploaded.every((w) => w?.validationStatus !== 'ERROR');
  };

  // Step 1: Upload / Replace / Delete
  const handleUpload = async (type: WorkbookType, file: File) => {
    try {
      const meta = await EilApi.uploadWorkbook(type, file);
      const nextWorkbooks = { ...workbooks, [type]: meta };
      setWorkbooks(nextWorkbooks);

      const updatedMappings = await EilApi.getMappings();
      setMappings(updatedMappings);

      setReconciliation(null);
      setSelectedJobs([]);
      setReviewItems({});
      setMaxUnlockedStep(1);

      showToast('success', `Uploaded ${meta.fileName}`);
    } catch (err: any) {
      showToast('error', err.message || `Failed to upload ${type}`);
      throw err;
    }
  };

  const handleDelete = async (type: WorkbookType) => {
    try {
      await EilApi.deleteWorkbook(type);
      const nextWorkbooks = { ...workbooks, [type]: null };
      setWorkbooks(nextWorkbooks);

      const updatedMappings = await EilApi.getMappings();
      setMappings(updatedMappings);

      setReconciliation(null);
      setSelectedJobs([]);
      setReviewItems({});
      setCurrentStep(1);
      setMaxUnlockedStep(1);

      showToast('success', 'File removed.');
    } catch (err: any) {
      showToast('error', err.message || 'Could not remove file.');
    }
  };

  const handleReset = async () => {
    try {
      await EilApi.resetWorkbooks();
      setWorkbooks({ excel1: null, excel2: null, excel3: null });
      setReconciliation(null);
      setSelectedJobs([]);
      setReviewItems({});
      setActiveProject(null);
      setCurrentStep(1);
      setMaxUnlockedStep(1);
      showToast('success', 'All uploaded files cleared.');
    } catch (err: any) {
      showToast('error', err.message || 'Could not clear files.');
    }
  };

  const handleUpdateMapping = async (
    type: WorkbookType,
    sheetName: string,
    fields: ColumnMappingField[]
  ) => {
    try {
      const updated = await EilApi.updateMapping(type, sheetName, fields);
      setMappings(updated);

      // Re-run active step in place so column fixes immediately refresh fetched data without losing progress
      if (currentStep >= 2 && hasValidSource(workbooks)) {
        const recon = await EilApi.reconcileJobs(evaluationMonth);
        setReconciliation(recon);
        const validSet = new Set(recon.jobs.map((j) => j.jobNumber));
        const keptSelected = selectedJobs.filter((j) => validSet.has(j));
        setSelectedJobs(keptSelected);

        if (currentStep === 3 && keptSelected.length > 0) {
          await EilApi.runRuleAnalysis(keptSelected, evaluationMonth);
          const rev = await EilApi.getReviewItems();
          setReviewItems(rev);
          showToast('success', 'Column updated and manhours recalculated.');
        } else {
          setReviewItems({});
          if (currentStep === 3) {
            setCurrentStep(2);
            setMaxUnlockedStep(2);
          }
          showToast('success', 'Column mapping updated.');
        }
      } else {
        setReconciliation(null);
        setSelectedJobs([]);
        setReviewItems({});
        setMaxUnlockedStep(1);
      }
    } catch (err: any) {
      showToast('error', err.message || 'Could not update column mapping.');
    }
  };

  // Step 1 -> Step 2 (Discover all jobs across Excel 1 & Excel 2, starting unchecked)
  const handleProceedToSelectJobs = async () => {
    if (!hasValidSource(workbooks)) {
      showToast('error', 'Upload Consolidated Report or Call Logs first.');
      return;
    }
    setIsProcessing(true);
    try {
      const validation = await EilApi.validateMappings();
      if (!validation.isValid) {
        setIsColumnsDrawerOpen(true);
        showToast('error', validation.errors[0] || 'Check column mappings before continuing.');
        return;
      }

      const recon = await EilApi.reconcileJobs(evaluationMonth);
      setReconciliation(recon);
      setSelectedJobs([]);
      setReviewItems({});
      setCurrentStep(2);
      setMaxUnlockedStep(2);
      EilApi.syncWorkflowStep(2, evaluationMonth).catch(console.error);
    } catch (err: any) {
      showToast('error', err.message || 'Could not load jobs from uploaded files.');
    } finally {
      setIsProcessing(false);
    }
  };

  const handleSelectedJobsChange = (jobs: string[]) => {
    setSelectedJobs(jobs);
    setReviewItems({});
    setMaxUnlockedStep(2);
  };

  // Step 2 -> Step 3 (Calculate strictly selected jobs & jump directly to Review & Download)
  const handleCalculateSelected = async () => {
    if (selectedJobs.length === 0) {
      showToast('error', 'Select at least one job first.');
      return;
    }
    setIsProcessing(true);
    try {
      await EilApi.runRuleAnalysis(selectedJobs, evaluationMonth);
      const rev = await EilApi.getReviewItems();
      setReviewItems(rev);
      setActiveProject(null);
      setCurrentStep(3);
      setMaxUnlockedStep(3);
      EilApi.syncWorkflowStep(3, evaluationMonth).catch(console.error);
    } catch (err: any) {
      showToast('error', err.message || 'Could not calculate selected jobs.');
    } finally {
      setIsProcessing(false);
    }
  };

  // Step 3: Inline Edits, Row Delete, and 1-Click Excel Download
  const handleUpdateReviewItem = async (jobNumber: string, updates: Partial<ReviewItem>) => {
    try {
      const updated = await EilApi.updateReviewItem(jobNumber, updates);
      setReviewItems((prev) => ({ ...prev, [jobNumber]: updated }));
    } catch (err: any) {
      showToast('error', err.message || 'Could not save change.');
    }
  };

  const handleDeleteReviewItem = async (jobNumber: string) => {
    try {
      const updated = await EilApi.deleteReviewItem(jobNumber);
      setReviewItems(updated);
      setSelectedJobs((prev) => prev.filter((j) => j !== jobNumber));
    } catch (err: any) {
      showToast('error', err.message || 'Could not remove job.');
    }
  };

  const handleDownloadExcel = async (): Promise<string | null> => {
    setIsProcessing(true);
    try {
      const report = await EilApi.generateOutput();
      const { blob, fileName: blobName } = await EilApi.downloadOutputBlob();
      const fileName =
        blobName || report?.generatedOutput?.fileName || `EIL_Manhour_${evaluationMonth}.xlsx`;

      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);

      showToast('success', `Downloaded ${fileName}`);
      return fileName;
    } catch (err: any) {
      showToast('error', err.message || 'Could not generate Excel file.');
      return null;
    } finally {
      setIsProcessing(false);
    }
  };

  // Evaluation Month Change (auto-refreshes active Step 2 or Step 3)
  const handleEvaluationMonthChange = async (month: string) => {
    setEvaluationMonth(month);
    EilApi.syncWorkflowStep(currentStep, month).catch(console.error);

    if (currentStep === 2 && hasValidSource(workbooks)) {
      try {
        const recon = await EilApi.reconcileJobs(month);
        setReconciliation(recon);
      } catch (err) {
        console.warn('Could not refresh jobs for month change:', err);
      }
    } else if (currentStep === 3 && selectedJobs.length > 0 && hasValidSource(workbooks)) {
      setIsProcessing(true);
      try {
        const recon = await EilApi.reconcileJobs(month);
        setReconciliation(recon);
        await EilApi.runRuleAnalysis(selectedJobs, month);
        const rev = await EilApi.getReviewItems();
        setReviewItems(rev);
      } catch (err: any) {
        showToast('error', err.message || 'Could not recalculate for selected month.');
      } finally {
        setIsProcessing(false);
      }
    }
  };

  // Saved Projects (Final Review & Download Snapshots)
  const handleSaveProject = async (name: string, description: string) => {
    try {
      const saved = await EilApi.saveProject(name, description);
      const updatedList = await EilApi.listProjects();
      setProjects(updatedList);
      setActiveProject({
        id: saved.id,
        name: saved.name,
        savedAt: saved.savedAt || saved.createdAt,
      });
      showToast('success', `Saved "${saved.name}"`);
    } catch (err: any) {
      showToast('error', err.message || 'Could not save project.');
      throw err;
    }
  };

  const handleRenameProject = async (id: string, newName: string) => {
    try {
      const updated = await EilApi.renameProject(id, newName);
      const updatedList = await EilApi.listProjects();
      setProjects(updatedList);
      setActiveProject((prev) =>
        prev && prev.id === id ? { ...prev, name: updated.name } : prev
      );
      showToast('success', `Renamed to "${updated.name}"`);
    } catch (err: any) {
      showToast('error', err.message || 'Could not rename project.');
      throw err;
    }
  };

  const handleLoadProject = async (id: string) => {
    try {
      const proj = await EilApi.loadProject(id);
      const restoredWorkbooks = await EilApi.fetchWorkbooks();
      const session = await EilApi.getSessionState();

      setWorkbooks(restoredWorkbooks);
      if (session?.mappings) setMappings(session.mappings);

      const targetMonth = proj.evaluationMonth || session?.evaluationMonth || evaluationMonth;
      setEvaluationMonth(targetMonth);

      const rev = await EilApi.getReviewItems();
      const safeRev = rev || proj.reviewItems || {};
      setReviewItems(safeRev);

      const restoredSelected =
        session?.selectedJobs && session.selectedJobs.length > 0
          ? session.selectedJobs
          : proj.selectedJobs && proj.selectedJobs.length > 0
          ? proj.selectedJobs
          : Object.keys(safeRev);
      setSelectedJobs(restoredSelected);

      if (hasValidSource(restoredWorkbooks)) {
        const recon = await EilApi.reconcileJobs(targetMonth);
        setReconciliation(recon);
      } else {
        setReconciliation(null);
      }

      const hasRev = Object.keys(safeRev).length > 0;
      const mappedStep = hasRev ? 3 : hasValidSource(restoredWorkbooks) ? 2 : 1;
      setCurrentStep(mappedStep);
      setMaxUnlockedStep(mappedStep);
      setActiveProject({
        id: proj.id,
        name: proj.name,
        savedAt: proj.savedAt || proj.createdAt,
      });

      showToast('success', `Opened "${proj.name}"`);
    } catch (err: any) {
      showToast('error', err.message || 'Could not load project.');
      throw err;
    }
  };

  const handleDeleteProject = async (id: string) => {
    try {
      await EilApi.deleteProject(id);
      const updatedList = await EilApi.listProjects();
      setProjects(updatedList);
      setActiveProject((prev) => (prev && prev.id === id ? null : prev));
      showToast('success', 'Project deleted.');
    } catch (err: any) {
      showToast('error', err.message || 'Could not delete project.');
    }
  };

  const hasAnyWorkbook = Boolean(workbooks.excel1 || workbooks.excel2 || workbooks.excel3);
  const reviewItemsCount = Object.keys(reviewItems || {}).length;
  const reviewTotalManhours = (Object.values(reviewItems || {}) as ReviewItem[]).reduce(
    (sum, item) => sum + (Number(item.total) || 0),
    0
  );

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col text-slate-900">
      <Header
        currentStep={currentStep}
        maxUnlockedStep={maxUnlockedStep}
        onSelectStep={(step) => {
          if (step > maxUnlockedStep) return;
          if (step === 2 && !hasValidSource(workbooks)) {
            setCurrentStep(1);
            return;
          }
          setCurrentStep(step);
        }}
        evaluationMonth={evaluationMonth}
        detectedTimeZone={detectedTimeZone}
        currentTimezoneMonth={currentTimezoneMonth}
        onEvaluationMonthChange={handleEvaluationMonthChange}
        onOpenSaveModal={() => setIsSaveModalOpen(true)}
        onOpenLoadModal={() => setIsLoadModalOpen(true)}
        onReset={handleReset}
        hasWorkbooks={hasAnyWorkbook}
      />

      {/* Toast Notification */}
      {toastMessage && (
        <div
          role="status"
          className={`fixed bottom-5 right-5 z-50 flex items-center gap-2.5 px-4 py-2.5 rounded-lg shadow-lg border text-xs font-medium bg-white ${
            toastMessage.type === 'success'
              ? 'border-emerald-200 text-emerald-800'
              : 'border-rose-200 text-rose-800'
          }`}
        >
          {toastMessage.type === 'success' ? (
            <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
          ) : (
            <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />
          )}
          <span>{toastMessage.text}</span>
        </div>
      )}

      {/* Main Workspace */}
      <main className="flex-1 w-full px-4 sm:px-6 py-8">
        {currentStep === 1 && (
          <Step1UploadView
            workbooks={workbooks}
            mappings={mappings}
            onUpload={handleUpload}
            onDelete={handleDelete}
            onOpenColumnsDrawer={() => setIsColumnsDrawerOpen(true)}
            onProceed={handleProceedToSelectJobs}
            isProcessing={isProcessing}
          />
        )}

        {currentStep === 2 && (
          <Step3JobSelectView
            reconciliation={reconciliation}
            selectedJobs={selectedJobs}
            evaluationMonth={evaluationMonth}
            onSelectedJobsChange={handleSelectedJobsChange}
            onSwitchMonth={handleEvaluationMonthChange}
            onOpenColumnsDrawer={() => setIsColumnsDrawerOpen(true)}
            onBack={() => setCurrentStep(1)}
            onProceed={handleCalculateSelected}
            isRunning={isProcessing}
          />
        )}

        {currentStep === 3 && (
          <Step3ReviewDownloadView
            reviewItems={reviewItems}
            evaluationMonth={evaluationMonth}
            suggestedEvaluationMonth={reconciliation?.suggestedEvaluationMonth}
            activeProjectName={activeProject?.name || null}
            activeProjectSavedAt={activeProject?.savedAt || null}
            hasSourceWorkbooks={hasValidSource(workbooks)}
            onUpdateItem={handleUpdateReviewItem}
            onDeleteItem={handleDeleteReviewItem}
            onDownloadExcel={handleDownloadExcel}
            onOpenSaveModal={() => setIsSaveModalOpen(true)}
            onRenameActiveProject={
              activeProject ? (newName) => handleRenameProject(activeProject.id, newName) : undefined
            }
            onSwitchMonth={handleEvaluationMonthChange}
            onOpenColumnsDrawer={() => setIsColumnsDrawerOpen(true)}
            onBack={() => setCurrentStep(hasValidSource(workbooks) ? 2 : 1)}
            isDownloading={isProcessing}
          />
        )}
      </main>

      {/* Optional Column Mapping Drawer */}
      <ColumnMappingDrawer
        isOpen={isColumnsDrawerOpen}
        onClose={() => setIsColumnsDrawerOpen(false)}
        workbooks={workbooks}
        mappings={mappings}
        onUpdateMapping={handleUpdateMapping}
      />

      {/* Saved Project Modals */}
      <SaveProjectModal
        isOpen={isSaveModalOpen}
        onClose={() => setIsSaveModalOpen(false)}
        onSave={handleSaveProject}
        evaluationMonth={evaluationMonth}
        jobCount={reviewItemsCount}
        totalManhours={reviewTotalManhours}
        hasReviewData={reviewItemsCount > 0}
      />

      <LoadProjectModal
        isOpen={isLoadModalOpen}
        onClose={() => setIsLoadModalOpen(false)}
        projects={projects}
        onLoad={handleLoadProject}
        onRename={handleRenameProject}
        onDelete={handleDeleteProject}
      />
    </div>
  );
}
