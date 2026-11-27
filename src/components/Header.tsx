import React, { useState, useRef, useEffect } from 'react';
import { Calendar, Check, FolderOpen, Save, RotateCcw, ChevronDown, BarChart3 } from 'lucide-react';

interface HeaderProps {
  activeView: 'WORKFLOW' | 'REPORTS';
  currentStep: number;
  maxUnlockedStep: number;
  onSelectStep: (step: number) => void;
  onSelectReports: () => void;
  evaluationMonth: string;
  detectedTimeZone: string;
  currentTimezoneMonth: string;
  onEvaluationMonthChange: (month: string) => void;
  onOpenSaveModal: () => void;
  onOpenLoadModal: () => void;
  onReset: () => void;
  hasWorkbooks: boolean;
}

const STEPS = [
  { id: 1, label: 'Upload' },
  { id: 2, label: 'Select Jobs' },
  { id: 3, label: 'Review & Download' },
];

export const Header: React.FC<HeaderProps> = ({
  activeView,
  currentStep,
  maxUnlockedStep,
  onSelectStep,
  onSelectReports,
  evaluationMonth,
  detectedTimeZone,
  currentTimezoneMonth,
  onEvaluationMonthChange,
  onOpenSaveModal,
  onOpenLoadModal,
  onReset,
  hasWorkbooks,
}) => {
  const [menuOpen, setMenuOpen] = useState(false);
  const [confirmingReset, setConfirmingReset] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);

  const isManualMonth = evaluationMonth !== currentTimezoneMonth;

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        setMenuOpen(false);
        setConfirmingReset(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  return (
    <header className="sticky top-0 z-30 bg-white border-b border-slate-200">
      <div className="max-w-6xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-6">
        {/* Zone 1: Single-line Brand Wordmark */}
        <button
          type="button"
          onClick={() => onSelectStep(1)}
          className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 hover:text-blue-700 transition-colors cursor-pointer"
          style={{ fontFamily: 'var(--font-display)' }}
        >
          EIL Manhour
        </button>

        {/* Zone 2: Clean Inline Navigation (3 Workflow Steps + Shortfall Reports) */}
        <nav aria-label="Workspace navigation" className="hidden md:flex items-center gap-6">
          {STEPS.map((step) => {
            const isActive = activeView === 'WORKFLOW' && currentStep === step.id;
            const isCompleted = activeView === 'WORKFLOW' && currentStep > step.id;
            const isUnlocked = step.id <= maxUnlockedStep;

            return (
              <button
                key={step.id}
                type="button"
                disabled={!isUnlocked}
                onClick={() => isUnlocked && onSelectStep(step.id)}
                className={`flex items-center gap-2 py-1 text-sm font-medium whitespace-nowrap shrink-0 transition-colors border-b-2 ${
                  isActive
                    ? 'border-blue-700 text-slate-900 cursor-pointer'
                    : isUnlocked
                    ? 'border-transparent text-slate-600 hover:text-slate-900 cursor-pointer'
                    : 'border-transparent text-slate-400 cursor-not-allowed'
                }`}
              >
                <span
                  className={`w-5 h-5 rounded-full text-xs font-mono tabular-nums flex items-center justify-center ${
                    isActive
                      ? 'bg-blue-700 text-white'
                      : isCompleted
                      ? 'bg-emerald-600 text-white'
                      : isUnlocked
                      ? 'bg-slate-200 text-slate-700'
                      : 'bg-slate-100 text-slate-400'
                  }`}
                >
                  {isCompleted ? <Check className="w-3 h-3" /> : step.id}
                </span>
                <span>{step.label}</span>
              </button>
            );
          })}

          <span aria-hidden="true" className="h-4 w-px bg-slate-200 shrink-0" />

          <button
            type="button"
            id="nav-shortfall-reports-btn"
            onClick={onSelectReports}
            className={`py-1 text-sm font-medium whitespace-nowrap shrink-0 transition-colors border-b-2 cursor-pointer ${
              activeView === 'REPORTS'
                ? 'border-blue-700 text-slate-900'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            Shortfall Reports
          </button>
        </nav>

        {/* Zone 3: Month Selector & Compact Projects Menu */}
        <div className="flex items-center gap-3 shrink-0">
          <div
            className="flex items-center gap-2 h-9 px-2.5 bg-slate-50 border border-slate-200 rounded-lg"
            title={`Evaluation month (${isManualMonth ? 'Manual' : detectedTimeZone})`}
          >
            <Calendar className="w-3.5 h-3.5 text-slate-500 shrink-0" />
            <input
              type="month"
              id="evaluation-month-picker"
              value={evaluationMonth}
              onChange={(e) => onEvaluationMonthChange(e.target.value)}
              aria-label="Evaluation Month"
              className="bg-transparent text-xs font-mono font-medium text-slate-800 focus:outline-none cursor-pointer tabular-nums"
            />
            {isManualMonth && (
              <button
                type="button"
                onClick={() => onEvaluationMonthChange(currentTimezoneMonth)}
                className="text-xs font-medium text-blue-700 hover:text-blue-800 whitespace-nowrap shrink-0 pl-1 border-l border-slate-200 cursor-pointer"
                title={`Reset to current month (${currentTimezoneMonth})`}
              >
                Current
              </button>
            )}
          </div>

          <div className="relative" ref={menuRef}>
            <button
              type="button"
              id="projects-menu-btn"
              onClick={() => {
                setMenuOpen((prev) => !prev);
                setConfirmingReset(false);
              }}
              className="h-9 px-3.5 flex items-center gap-1.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <span>Projects</span>
              <ChevronDown className="w-3.5 h-3.5 text-slate-400" />
            </button>

            {menuOpen && (
              <div className="absolute right-0 mt-1.5 w-56 bg-white border border-slate-200 rounded-lg shadow-lg py-1 z-40">
                <button
                  type="button"
                  id="save-project-btn"
                  onClick={() => {
                    setMenuOpen(false);
                    onOpenSaveModal();
                  }}
                  className="w-full px-3.5 py-2 text-left text-xs font-medium text-slate-700 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
                >
                  <Save className="w-3.5 h-3.5 text-slate-500" />
                  Save Project
                </button>
                <button
                  type="button"
                  id="open-project-btn"
                  onClick={() => {
                    setMenuOpen(false);
                    onOpenLoadModal();
                  }}
                  className="w-full px-3.5 py-2 text-left text-xs font-medium text-slate-700 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
                >
                  <FolderOpen className="w-3.5 h-3.5 text-slate-500" />
                  Open Saved Project
                </button>
                <button
                  type="button"
                  id="menu-shortfall-reports-btn"
                  onClick={() => {
                    setMenuOpen(false);
                    onSelectReports();
                  }}
                  className="w-full px-3.5 py-2 text-left text-xs font-medium text-slate-700 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
                >
                  <BarChart3 className="w-3.5 h-3.5 text-slate-500" />
                  Quarterly &amp; Yearly Shortfall
                </button>

                {hasWorkbooks && (
                  <>
                    <div className="my-1 border-t border-slate-100" />
                    {confirmingReset ? (
                      <div className="px-3 py-2 flex items-center justify-between gap-2">
                        <span className="text-xs text-rose-700 font-medium">Clear all?</span>
                        <div className="flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              setConfirmingReset(false);
                              setMenuOpen(false);
                              onReset();
                            }}
                            className="px-2 py-1 bg-rose-600 hover:bg-rose-700 text-white rounded text-xs font-medium cursor-pointer"
                          >
                            Yes
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmingReset(false)}
                            className="px-2 py-1 text-slate-600 hover:bg-slate-100 rounded text-xs cursor-pointer"
                          >
                            No
                          </button>
                        </div>
                      </div>
                    ) : (
                      <button
                        type="button"
                        id="reset-workbooks-btn"
                        onClick={() => setConfirmingReset(true)}
                        className="w-full px-3.5 py-2 text-left text-xs font-medium text-rose-600 hover:bg-rose-50 flex items-center gap-2 cursor-pointer"
                      >
                        <RotateCcw className="w-3.5 h-3.5" />
                        Clear Uploaded Files
                      </button>
                    )}
                  </>
                )}
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Mobile Compact Stepper Bar */}
      <div className="md:hidden border-t border-slate-100 px-4 py-2 flex items-center justify-between gap-2 bg-slate-50/70 overflow-x-auto">
        {STEPS.map((step) => {
          const isActive = activeView === 'WORKFLOW' && currentStep === step.id;
          const isUnlocked = step.id <= maxUnlockedStep;
          return (
            <button
              key={step.id}
              type="button"
              disabled={!isUnlocked}
              onClick={() => isUnlocked && onSelectStep(step.id)}
              className={`text-xs font-medium whitespace-nowrap ${
                isActive ? 'text-blue-700 font-semibold' : isUnlocked ? 'text-slate-600' : 'text-slate-400'
              }`}
            >
              {step.id}. {step.label}
            </button>
          );
        })}
        <button
          type="button"
          onClick={onSelectReports}
          className={`text-xs font-medium whitespace-nowrap ${
            activeView === 'REPORTS' ? 'text-blue-700 font-semibold' : 'text-slate-600'
          }`}
        >
          Shortfall
        </button>
      </div>
    </header>
  );
};

