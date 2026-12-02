import {
  SavedProject,
  ReviewItem,
  RollupPeriodMode,
  QuarterNumber,
  RollupMonthSlot,
  RollupQuarterSummary,
  RollupJobRow,
  RollupJobPeriodCell,
  ShortfallRollupResult,
  WorkbooksState,
  MappingsState,
  SavedProjectSourceInfo,
  SavedSourceWorkbookInfo,
  WorkbookType,
} from './types.ts';

const MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export const QUARTER_META: Record<
  QuarterNumber,
  { label: string; shortLabel: string; rangeLabel: string; months: [number, number, number] }
> = {
  1: { label: 'Q1 (Jan–Mar)', shortLabel: 'Q1', rangeLabel: 'Jan–Mar', months: [1, 2, 3] },
  2: { label: 'Q2 (Apr–Jun)', shortLabel: 'Q2', rangeLabel: 'Apr–Jun', months: [4, 5, 6] },
  3: { label: 'Q3 (Jul–Sep)', shortLabel: 'Q3', rangeLabel: 'Jul–Sep', months: [7, 8, 9] },
  4: { label: 'Q4 (Oct–Dec)', shortLabel: 'Q4', rangeLabel: 'Oct–Dec', months: [10, 11, 12] },
};

function round2(n: number): number {
  return Math.round((Number(n) || 0) * 100) / 100;
}

export function getQuarterForMonth(monthIndex1Based: number): QuarterNumber {
  if (monthIndex1Based <= 3) return 1;
  if (monthIndex1Based <= 6) return 2;
  if (monthIndex1Based <= 9) return 3;
  return 4;
}

export function getMonthKey(year: number, monthIndex1Based: number): string {
  return `${year}-${String(monthIndex1Based).padStart(2, '0')}`;
}

export function getQuarterMonthIndices(quarter: QuarterNumber): number[] {
  return [...QUARTER_META[quarter].months];
}

export function getYearMonthIndices(): number[] {
  return [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
}

export function getAvailableRollupYears(projects: SavedProject[], fallbackYear?: number): number[] {
  const yearSet = new Set<number>();
  if (fallbackYear && Number.isInteger(fallbackYear)) {
    yearSet.add(fallbackYear);
  }
  for (const p of projects || []) {
    const m = (p.evaluationMonth || '').match(/^(\d{4})-(\d{2})$/);
    if (m) {
      const yr = parseInt(m[1], 10);
      if (!Number.isNaN(yr)) yearSet.add(yr);
    }
  }
  if (yearSet.size === 0) {
    yearSet.add(new Date().getFullYear());
  }
  return Array.from(yearSet).sort((a, b) => b - a);
}

/**
 * Build structured source-fetch metadata from active workbooks and mappings.
 * Stored inside SavedProject.sourceInfo so Step 2 and Shortfall Reports
 * always know exactly which Excel files, sheets, rows, and columns were fetched.
 */
export function buildProjectSourceInfo(
  workbooksState: WorkbooksState,
  mappingsState?: Partial<MappingsState>
): SavedProjectSourceInfo {
  const buildOne = (type: WorkbookType): SavedSourceWorkbookInfo | null => {
    const wb = workbooksState?.[type];
    if (!wb) return null;
    const mapping = mappingsState?.[type];
    const selectedSheet = mapping?.selectedSheet || wb.activeSheet || wb.sheets?.[0]?.name || '';
    const sheetMeta = wb.sheets?.find((s) => s.name === selectedSheet) || wb.sheets?.[0];
    const mappedColumns: Record<string, string> = {};
    if (mapping?.fields) {
      for (const f of mapping.fields) {
        if (f.mappedHeader) {
          mappedColumns[f.label || f.canonicalField] = f.mappedHeader;
        }
      }
    }
    return {
      workbookType: type,
      fileName: wb.fileName,
      selectedSheet,
      rowCount: sheetMeta?.rowCount ?? 0,
      mappedColumns,
    };
  };

  return {
    excel1: buildOne('excel1'),
    excel2: buildOne('excel2'),
    excel3: buildOne('excel3'),
  };
}

function getProjectTimestamp(p: SavedProject): number {
  const raw = p.savedAt || p.updatedAt || p.createdAt || '';
  const ts = Date.parse(raw);
  return Number.isNaN(ts) ? 0 : ts;
}

function getReviewItemsForProject(project: SavedProject): ReviewItem[] {
  const map = project.reviewItems || {};
  return Object.values(map).filter(
    (item): item is ReviewItem =>
      Boolean(item && typeof item === 'object' && typeof item.jobNumber === 'string' && item.jobNumber.trim().length > 0)
  );
}

function parseNumericAssignedWh(val: unknown): number | null {
  if (val === null || val === undefined || val === '') return null;
  const num = Number(val);
  if (Number.isNaN(num) || num < 0) return null;
  return round2(num);
}

export interface ComputeShortfallRollupInput {
  mode: RollupPeriodMode;
  year: number;
  quarter?: QuarterNumber;
  projects: SavedProject[];
  /**
   * Optional per-month manual override map (`YYYY-MM` -> projectId or `null` to exclude).
   * If a monthKey is omitted (`undefined`), the latest saved project for that month is auto-picked.
   */
  monthProjectOverrides?: Record<string, string | null | undefined>;
}

/**
 * Deterministic Calendar-Year Quarterly & Yearly Shortfall Rollup Engine.
 * Consumed identically by UI views, server Excel export, and client local fallback.
 */
export function computeShortfallRollup(input: ComputeShortfallRollupInput): ShortfallRollupResult {
  const mode: RollupPeriodMode = input.mode === 'YEARLY' ? 'YEARLY' : 'QUARTERLY';
  const year = Number(input.year) || new Date().getFullYear();
  const quarter: QuarterNumber =
    input.quarter === 1 || input.quarter === 2 || input.quarter === 3 || input.quarter === 4
      ? input.quarter
      : 1;
  const overrides = input.monthProjectOverrides || {};

  // Index saved projects by evaluationMonth (YYYY-MM), sorted newest first
  const projectsByMonth = new Map<string, SavedProject[]>();
  for (const p of input.projects || []) {
    const key = (p.evaluationMonth || '').trim();
    if (!/^\d{4}-\d{2}$/.test(key)) continue;
    const list = projectsByMonth.get(key) || [];
    list.push(p);
    projectsByMonth.set(key, list);
  }
  for (const [, list] of projectsByMonth.entries()) {
    list.sort((a, b) => getProjectTimestamp(b) - getProjectTimestamp(a));
  }

  const monthIndices = mode === 'QUARTERLY' ? getQuarterMonthIndices(quarter) : getYearMonthIndices();

  const monthSlots: RollupMonthSlot[] = [];

  // Job accumulation structures
  interface JobAcc {
    jobNumber: string;
    foiNumber?: string;
    monthsActive: number;
    assignedMonthsCount: number;
    expediting: number;
    inspection: number;
    others: number;
    meeting: number;
    periodTotalManhours: number;
    periodAssignedWhSum: number;
    periodShortfallSum: number;
    hasAnyAssigned: boolean;
    byMonth: Record<string, RollupJobPeriodCell>;
    byQuarterAcc: Record<
      QuarterNumber,
      {
        totalManhours: number;
        assignedWhSum: number;
        shortfallSum: number;
        hasAnyAssigned: boolean;
        hasData: boolean;
      }
    >;
  }

  const jobMap = new Map<string, JobAcc>();

  const ensureJobAcc = (jobNumber: string, foiNumber?: string): JobAcc => {
    let acc = jobMap.get(jobNumber);
    if (!acc) {
      acc = {
        jobNumber,
        foiNumber,
        monthsActive: 0,
        assignedMonthsCount: 0,
        expediting: 0,
        inspection: 0,
        others: 0,
        meeting: 0,
        periodTotalManhours: 0,
        periodAssignedWhSum: 0,
        periodShortfallSum: 0,
        hasAnyAssigned: false,
        byMonth: {},
        byQuarterAcc: {
          1: { totalManhours: 0, assignedWhSum: 0, shortfallSum: 0, hasAnyAssigned: false, hasData: false },
          2: { totalManhours: 0, assignedWhSum: 0, shortfallSum: 0, hasAnyAssigned: false, hasData: false },
          3: { totalManhours: 0, assignedWhSum: 0, shortfallSum: 0, hasAnyAssigned: false, hasData: false },
          4: { totalManhours: 0, assignedWhSum: 0, shortfallSum: 0, hasAnyAssigned: false, hasData: false },
        },
      };
      jobMap.set(jobNumber, acc);
    } else if (!acc.foiNumber && foiNumber) {
      acc.foiNumber = foiNumber;
    }
    return acc;
  };

  for (const mIdx of monthIndices) {
    const monthKey = getMonthKey(year, mIdx);
    const monthName = MONTH_SHORT[mIdx - 1] || String(mIdx);
    const shortLabel = `${monthName} ${year}`;
    const q = getQuarterForMonth(mIdx);
    const availableProjects = projectsByMonth.get(monthKey) || [];

    const hasExplicitOverride = Object.prototype.hasOwnProperty.call(overrides, monthKey);
    const overrideVal = hasExplicitOverride ? overrides[monthKey] : undefined;

    let selectedProject: SavedProject | null = null;
    let isExcluded = false;
    let isAutoSelected = false;

    if (overrideVal === null) {
      isExcluded = true;
    } else if (typeof overrideVal === 'string' && overrideVal.trim().length > 0) {
      const found = availableProjects.find((p) => p.id === overrideVal);
      if (found) {
        selectedProject = found;
        isAutoSelected = false;
      } else if (availableProjects.length > 0) {
        selectedProject = availableProjects[0];
        isAutoSelected = true;
      }
    } else if (availableProjects.length > 0) {
      selectedProject = availableProjects[0];
      isAutoSelected = true;
    }

    let expediting = 0;
    let inspection = 0;
    let others = 0;
    let meeting = 0;
    let totalManhours = 0;
    let assignedWhSum = 0;
    let shortfallSum = 0;
    let assignedJobCount = 0;
    let jobCount = 0;

    if (selectedProject) {
      const items = getReviewItemsForProject(selectedProject);
      jobCount = items.length;

      for (const item of items) {
        const exp = Number(item.expediting) || 0;
        const insp = Number(item.inspection) || 0;
        const oth = Number(item.others) || 0;
        const mtg = Number(item.meeting) || 0;
        const tot = Number(item.total) || 0;
        const awh = parseNumericAssignedWh(item.assignedWh);
        const sf = awh !== null ? round2(awh - tot) : null;

        expediting += exp;
        inspection += insp;
        others += oth;
        meeting += mtg;
        totalManhours += tot;

        if (awh !== null && sf !== null) {
          assignedWhSum += awh;
          shortfallSum += sf;
          assignedJobCount += 1;
        }

        const acc = ensureJobAcc(item.jobNumber.trim(), item.foiNumber);
        acc.monthsActive += 1;
        acc.expediting += exp;
        acc.inspection += insp;
        acc.others += oth;
        acc.meeting += mtg;
        acc.periodTotalManhours += tot;

        if (awh !== null && sf !== null) {
          acc.hasAnyAssigned = true;
          acc.assignedMonthsCount += 1;
          acc.periodAssignedWhSum += awh;
          acc.periodShortfallSum += sf;
        }

        acc.byMonth[monthKey] = {
          key: monthKey,
          totalManhours: round2(tot),
          assignedWh: awh,
          shortfall: sf,
          hasData: true,
        };

        const qAcc = acc.byQuarterAcc[q];
        qAcc.hasData = true;
        qAcc.totalManhours += tot;
        if (awh !== null && sf !== null) {
          qAcc.hasAnyAssigned = true;
          qAcc.assignedWhSum += awh;
          qAcc.shortfallSum += sf;
        }
      }
    }

    monthSlots.push({
      monthKey,
      monthIndex: mIdx,
      shortLabel,
      monthName,
      quarter: q,
      availableProjects,
      selectedProjectId: selectedProject?.id || null,
      selectedProject,
      isExcluded,
      isAutoSelected,
      jobCount,
      expediting: round2(expediting),
      inspection: round2(inspection),
      others: round2(others),
      meeting: round2(meeting),
      totalManhours: round2(totalManhours),
      assignedWh: assignedJobCount > 0 ? round2(assignedWhSum) : null,
      shortfall: assignedJobCount > 0 ? round2(shortfallSum) : null,
      assignedJobCount,
    });
  }

  // Quarter summaries (1 quarter for QUARTERLY mode, 4 quarters for YEARLY mode)
  const quartersToSummarize: QuarterNumber[] = mode === 'QUARTERLY' ? [quarter] : [1, 2, 3, 4];
  const quarterSummaries: RollupQuarterSummary[] = quartersToSummarize.map((q) => {
    const qSlots = monthSlots.filter((s) => s.quarter === q);
    const included = qSlots.filter((s) => s.selectedProject !== null);
    const uniqueJobsInQ = new Set<string>();
    let expediting = 0;
    let inspection = 0;
    let others = 0;
    let meeting = 0;
    let totalManhours = 0;
    let assignedWhSum = 0;
    let shortfallSum = 0;
    let hasAnyAssigned = false;

    for (const s of included) {
      expediting += s.expediting;
      inspection += s.inspection;
      others += s.others;
      meeting += s.meeting;
      totalManhours += s.totalManhours;
      if (s.assignedWh !== null && s.shortfall !== null) {
        hasAnyAssigned = true;
        assignedWhSum += s.assignedWh;
        shortfallSum += s.shortfall;
      }
      if (s.selectedProject) {
        for (const item of getReviewItemsForProject(s.selectedProject)) {
          uniqueJobsInQ.add(item.jobNumber.trim());
        }
      }
    }

    return {
      quarter: q,
      label: QUARTER_META[q].label,
      shortLabel: QUARTER_META[q].shortLabel,
      monthsCovered: included.length,
      totalMonths: 3,
      jobCount: uniqueJobsInQ.size,
      expediting: round2(expediting),
      inspection: round2(inspection),
      others: round2(others),
      meeting: round2(meeting),
      totalManhours: round2(totalManhours),
      assignedWh: hasAnyAssigned ? round2(assignedWhSum) : null,
      shortfall: hasAnyAssigned ? round2(shortfallSum) : null,
    };
  });

  // Finalize sorted job rows
  const jobRows: RollupJobRow[] = Array.from(jobMap.values())
    .sort((a, b) => a.jobNumber.localeCompare(b.jobNumber))
    .map((acc) => {
      const byQuarter = {} as Record<QuarterNumber, RollupJobPeriodCell>;
      ([1, 2, 3, 4] as QuarterNumber[]).forEach((q) => {
        const qa = acc.byQuarterAcc[q];
        byQuarter[q] = {
          key: `Q${q}`,
          totalManhours: round2(qa.totalManhours),
          assignedWh: qa.hasAnyAssigned ? round2(qa.assignedWhSum) : null,
          shortfall: qa.hasAnyAssigned ? round2(qa.shortfallSum) : null,
          hasData: qa.hasData,
        };
      });

      return {
        jobNumber: acc.jobNumber,
        foiNumber: acc.foiNumber,
        monthsActive: acc.monthsActive,
        assignedMonthsCount: acc.assignedMonthsCount,
        expediting: round2(acc.expediting),
        inspection: round2(acc.inspection),
        others: round2(acc.others),
        meeting: round2(acc.meeting),
        periodTotalManhours: round2(acc.periodTotalManhours),
        periodAssignedWh: acc.hasAnyAssigned ? round2(acc.periodAssignedWhSum) : null,
        periodShortfall: acc.hasAnyAssigned ? round2(acc.periodShortfallSum) : null,
        byMonth: acc.byMonth,
        byQuarter,
      };
    });

  // Grand Totals across all included months
  const includedSlots = monthSlots.filter((s) => s.selectedProject !== null);
  let grandExp = 0;
  let grandInsp = 0;
  let grandOth = 0;
  let grandMtg = 0;
  let grandTot = 0;
  let grandAwh = 0;
  let grandSf = 0;
  let grandHasAssigned = false;

  for (const s of includedSlots) {
    grandExp += s.expediting;
    grandInsp += s.inspection;
    grandOth += s.others;
    grandMtg += s.meeting;
    grandTot += s.totalManhours;
    if (s.assignedWh !== null && s.shortfall !== null) {
      grandHasAssigned = true;
      grandAwh += s.assignedWh;
      grandSf += s.shortfall;
    }
  }

  const periodLabel =
    mode === 'QUARTERLY'
      ? `Q${quarter} ${year} (${QUARTER_META[quarter].rangeLabel})`
      : `Calendar Year ${year} (Jan–Dec)`;

  return {
    mode,
    year,
    quarter,
    periodLabel,
    monthSlots,
    quarterSummaries,
    jobRows,
    grandTotals: {
      monthsIncluded: includedSlots.length,
      totalMonthsInPeriod: monthSlots.length,
      uniqueJobCount: jobRows.length,
      expediting: round2(grandExp),
      inspection: round2(grandInsp),
      others: round2(grandOth),
      meeting: round2(grandMtg),
      totalManhours: round2(grandTot),
      assignedWh: grandHasAssigned ? round2(grandAwh) : null,
      shortfall: grandHasAssigned ? round2(grandSf) : null,
    },
  };
}

export interface MonthlyExportShortfallTimeline {
  year: number;
  activeQuarter: QuarterNumber;
  activeMonthKey: string;
  activeMonthLabel: string;
  quarterRollup: ShortfallRollupResult;
  yearlyRollup: ShortfallRollupResult;
}

export interface BuildMonthlyExportTimelineInput {
  evaluationMonth: string;
  activeReviewItems: Record<string, ReviewItem>;
  selectedJobs?: string[];
  savedProjects?: SavedProject[];
}

/**
 * Builds the Calendar-Year Quarter (3-month) + Annual (4-quarter) Shortfall Timeline
 * embedded as Sheet 2 of the monthly output Excel workbook.
 *
 * - Overlays the active Step 3 session's approved items for `evaluationMonth` so Sheet 2
 *   always matches Sheet 1 even before saving.
 * - Pulls all other months of the same Calendar Year automatically from saved monthly projects
 *   (latest save per month).
 * - Leaves unsaved months blank until saved.
 */
export function buildMonthlyExportShortfallTimeline(
  input: BuildMonthlyExportTimelineInput
): MonthlyExportShortfallTimeline {
  const m = (input.evaluationMonth || '').trim().match(/^(\d{4})-(\d{2})$/);
  const now = new Date();
  const year = m ? parseInt(m[1], 10) : now.getFullYear();
  const monthIdx = m ? Math.min(12, Math.max(1, parseInt(m[2], 10))) : now.getMonth() + 1;
  const activeMonthKey = getMonthKey(year, monthIdx);
  const activeQuarter = getQuarterForMonth(monthIdx);
  const activeMonthLabel = `${MONTH_SHORT[monthIdx - 1] || String(monthIdx)} ${year}`;

  const selectedSet =
    Array.isArray(input.selectedJobs) && input.selectedJobs.length > 0
      ? new Set(input.selectedJobs.map((j) => (j || '').trim().toUpperCase()).filter(Boolean))
      : null;

  const filteredActiveItems: Record<string, ReviewItem> = {};
  for (const [k, item] of Object.entries(input.activeReviewItems || {})) {
    if (!item || !item.jobNumber) continue;
    if (item.approvalStatus === 'BLOCKED' || item.approvalStatus === 'FLAGGED') continue;
    const norm = item.jobNumber.trim().toUpperCase();
    if (selectedSet && !selectedSet.has(norm)) continue;
    filteredActiveItems[item.jobNumber.trim() || k] = item;
  }

  // Keep saved projects from other months intact; overlay active session as latest for activeMonthKey
  const otherMonthSaved = (input.savedProjects || []).filter(
    (p) => (p.evaluationMonth || '').trim() !== activeMonthKey
  );

  const liveActiveSnapshot: SavedProject = {
    id: `__active_${activeMonthKey}`,
    name: `Active Session — ${activeMonthLabel}`,
    evaluationMonth: activeMonthKey,
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
    savedAt: '9999-12-31T23:59:59.999Z',
    snapshotType: 'STEP2_AND_STEP3',
    currentStep: 3,
    workbooksState: { excel1: null, excel2: null, excel3: null },
    mappingsState: { excel1: null, excel2: null, excel3: null },
    selectedJobs: Object.keys(filteredActiveItems),
    calculations: {},
    reviewItems: filteredActiveItems,
  };

  const combinedProjects: SavedProject[] =
    Object.keys(filteredActiveItems).length > 0
      ? [...otherMonthSaved, liveActiveSnapshot]
      : [...(input.savedProjects || [])];

  const quarterRollup = computeShortfallRollup({
    mode: 'QUARTERLY',
    year,
    quarter: activeQuarter,
    projects: combinedProjects,
  });

  const yearlyRollup = computeShortfallRollup({
    mode: 'YEARLY',
    year,
    projects: combinedProjects,
  });

  return {
    year,
    activeQuarter,
    activeMonthKey,
    activeMonthLabel,
    quarterRollup,
    yearlyRollup,
  };
}
