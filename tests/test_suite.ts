import { EilDateParser } from '../server/dateParser';
import { ExcelService } from '../server/excelService';
import { ProjectStorage } from '../server/storage';
import { getCurrentMonthInTimeZone } from '../src/utils/timezoneMonth';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

console.log('--- TEST SUITE: EIL MANHOUR AUTOMATION & AUDIT ---');

let passed = 0;
let failed = 0;

function assert(condition: boolean, msg: string) {
  if (condition) {
    console.log(`  ✓ ${msg}`);
    passed++;
  } else {
    console.error(`  ✗ FAIL: ${msg}`);
    failed++;
  }
}

function assertEqual(actual: any, expected: any, msg: string) {
  if (actual === expected) {
    console.log(`  ✓ ${msg}`);
    passed++;
  } else {
    console.error(`  ✗ FAIL: ${msg} | Expected: ${expected}, Got: ${actual}`);
    failed++;
  }
}

// ============================================================================
// 1. DATE PARSER & REVIEW DATE EVALUATION
// ============================================================================
console.log('\n[1] Date Parser & Review Date Evaluation:');
{
  // Test Excel serial number
  const serialRes = EilDateParser.parse(45153);
  assert(serialRes.isValid, 'Excel serial number parses successfully');
  assertEqual(serialRes.formattedDate, '2023-08-15', 'Serial 45153 is 2023-08-15');

  // Test UK Date
  const ukRes = EilDateParser.parse('15/08/2026');
  assert(ukRes.isValid, '15/08/2026 parses as valid');
  assertEqual(ukRes.formattedDate, '2026-08-15', '15/08/2026 formats to 2026-08-15');

  // Test Inspection Multi-day Evaluation in Month
  const inspEval = EilDateParser.evaluateInspectionDates('2026-08-04', '2026-08-06', '2026-08', 3);
  assert(inspEval.isIncluded, 'Inspection in August 2026 is included for evaluation month 2026-08');
  assertEqual(inspEval.activeDays, 3, 'All 3 days fall within 2026-08');

  // Test Inspection Outside Month
  const inspOutside = EilDateParser.evaluateInspectionDates('2026-07-20', '2026-07-22', '2026-08', 3);
  assert(!inspOutside.isIncluded, 'Inspection in July 2026 is excluded for evaluation month 2026-08');
  assertEqual(inspOutside.activeDays, 0, '0 active days for July call evaluated in August');

  // Test QAP in Month vs Outside Month
  const qapIn = EilDateParser.evaluateQapDate('2026-08-10', '2026-08');
  assert(qapIn.isIncluded, 'QAP approved in 2026-08 is included');
  const qapOut = EilDateParser.evaluateQapDate('2025-08-10', '2026-08');
  assert(!qapOut.isIncluded, 'QAP approved in 2025 is excluded for 2026-08 evaluation');

  // Test Review Dates Evaluation
  const revSingle = EilDateParser.evaluateReviewDate('2026-10-01', '2026-10');
  assert(revSingle.isIncluded, 'Review date 2026-10-01 is included for 2026-10');
  assertEqual(revSingle.parsedDate, '2026-10-01', 'Review single date matched');

  const revComposite = EilDateParser.evaluateReviewDate('16,17-Oct-26', '2026-10');
  assert(revComposite.isIncluded, 'Review shorthand range 16,17-Oct-26 is included for 2026-10');

  const revCommaList = EilDateParser.evaluateReviewDate('12-Sep-26, 22-Oct-26', '2026-10');
  assert(revCommaList.isIncluded, 'Review composite list with October date is included for 2026-10');

  const revOutside = EilDateParser.evaluateReviewDate('15-Sep-26', '2026-10');
  assert(!revOutside.isIncluded, 'Review date in September is excluded for 2026-10 evaluation');
}

// ============================================================================
// 2. 20-POINT COMPREHENSIVE VERIFICATION FOR CLASSIFICATION & EXCEL 3 REMARKS
// ============================================================================
console.log('\n[2] Comprehensive 20-Point Verification Matrix:');
{
  const mockMapping1: any = {
    workbookType: 'excel1',
    selectedSheet: 'Sheet1',
    isValid: true,
    validationErrors: [],
    validationWarnings: [],
    fields: [
      { canonicalField: 'job_number', mappedHeader: 'Job No' },
      { canonicalField: 'balance_qty', mappedHeader: 'Balance Quantity' },
      { canonicalField: 'ocs_date', mappedHeader: 'OCS Date' },
      { canonicalField: 'head_rpo_to_job_monitor', mappedHeader: 'Head RPO' },
      { canonicalField: 'foi_number', mappedHeader: 'FOI Number' },
    ],
  };

  const mockMapping2: any = {
    workbookType: 'excel2',
    selectedSheet: 'Sheet1',
    isValid: true,
    validationErrors: [],
    validationWarnings: [],
    fields: [
      { canonicalField: 'job_number', mappedHeader: 'Job No' },
      { canonicalField: 'foi_number', mappedHeader: 'FOI Number' },
      { canonicalField: 'contractor', mappedHeader: 'Contractor/ Main Supplier' },
      { canonicalField: 'supplier', mappedHeader: 'Supplier' },
      { canonicalField: 'item', mappedHeader: 'Item' },
      { canonicalField: 'inspection_from', mappedHeader: 'Inspection Attended (From)' },
      { canonicalField: 'inspection_upto', mappedHeader: 'Inspection Attended(Upto)' },
      { canonicalField: 'review_dates', mappedHeader: 'Review dates' },
      { canonicalField: 'qap_approval', mappedHeader: 'QAP appl.' },
      { canonicalField: 'number_of_days', mappedHeader: 'No. of Days' },
    ],
  };

  const mockMapping3: any = {
    workbookType: 'excel3',
    selectedSheet: 'Sheet1',
    isValid: true,
    validationErrors: [],
    validationWarnings: [],
    fields: [
      { canonicalField: 'job_number', mappedHeader: 'Job No' },
      { canonicalField: 'foi_number', mappedHeader: 'FOI Number' },
    ],
  };

  // POINT 1: Inspection dates present -> Days × 8 goes to Inspection, 0 to Others
  const rowsP1 = [
    {
      'Job No': 'J101',
      'Contractor/ Main Supplier': 'L&T',
      'Supplier': 'Micon',
      'Item': 'Gate Valves',
      'Inspection Attended (From)': '2026-10-05',
      'Inspection Attended(Upto)': '2026-10-06',
      'Review dates': '',
      'QAP appl.': '',
      'No. of Days': 2.0,
    },
  ];
  const resP1 = ExcelService.analyzeJob('J101', '2026-10', [], mockMapping1, rowsP1, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP1.inspection, 16, 'Point 1: Inspection = 2 days × 8 = 16 MH');
  assertEqual(resP1.others, 0, 'Point 1: Others = 0 MH');

  // POINT 2: No inspection dates, valid QAP in month -> Days × 1 goes to Others
  const rowsP2 = [
    {
      'Job No': 'J102',
      'Contractor/ Main Supplier': 'Toyo',
      'Supplier': 'Sulzer',
      'Item': 'Pumps',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '',
      'QAP appl.': '2026-10-12',
      'No. of Days': 1.0,
    },
  ];
  const resP2 = ExcelService.analyzeJob('J102', '2026-10', [], mockMapping1, rowsP2, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP2.inspection, 0, 'Point 2: Inspection = 0 MH');
  assertEqual(resP2.others, 1.0, 'Point 2: Others = 1.0 MH');

  // POINT 3: No inspection dates, no QAP, valid Review dates in month -> Days × 1 goes to Others
  const rowsP3 = [
    {
      'Job No': 'J103',
      'Contractor/ Main Supplier': 'Petrofac',
      'Supplier': 'FMC',
      'Item': 'Wellhead',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '2026-10-14',
      'QAP appl.': '',
      'No. of Days': 0.5,
    },
  ];
  const resP3 = ExcelService.analyzeJob('J103', '2026-10', [], mockMapping1, rowsP3, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP3.inspection, 0, 'Point 3: Inspection = 0 MH');
  assertEqual(resP3.others, 0.5, 'Point 3: Others = 0.5 MH from Review dates');

  // POINT 4: Both QAP and Review dates present without inspection -> Counted only ONCE under Others
  const rowsP4 = [
    {
      'Job No': 'J104',
      'Contractor/ Main Supplier': 'Saipem',
      'Supplier': 'Cameron',
      'Item': 'Choke Valve',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '2026-10-20',
      'QAP appl.': '2026-10-20',
      'No. of Days': 1.5,
    },
  ];
  const resP4 = ExcelService.analyzeJob('J104', '2026-10', [], mockMapping1, rowsP4, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP4.inspection, 0, 'Point 4: Inspection = 0 MH');
  assertEqual(resP4.others, 1.5, 'Point 4: Others = 1.5 MH counted only once');
  assert(resP4.warnings.some((w) => w.toLowerCase().includes('qap') && w.toLowerCase().includes('review')), 'Point 4: Overlap between QAP and Review dates flagged in warnings');

  // POINT 5: Inspection dates AND QAP present -> Inspection priority, Days × 8 to Inspection, 0 to Others, conflict flagged
  const rowsP5 = [
    {
      'Job No': 'J105',
      'Contractor/ Main Supplier': 'Bechtel',
      'Supplier': 'Rotork',
      'Item': 'Actuators',
      'Inspection Attended (From)': '2026-10-10',
      'Inspection Attended(Upto)': '2026-10-11',
      'Review dates': '',
      'QAP appl.': '2026-10-10',
      'No. of Days': 2.0,
    },
  ];
  const resP5 = ExcelService.analyzeJob('J105', '2026-10', [], mockMapping1, rowsP5, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP5.inspection, 16, 'Point 5: Inspection = 16 MH (Inspection priority)');
  assertEqual(resP5.others, 0, 'Point 5: Others = 0 MH (no double count)');
  assert(resP5.warnings.some((w) => w.toLowerCase().includes('overlap') || w.toLowerCase().includes('priority')), 'Point 5: Conflict flagged when inspection & QAP both present');

  // POINT 6: Inspection dates AND Review dates present -> Inspection priority, Days × 8 to Inspection, 0 to Others, conflict flagged
  const rowsP6 = [
    {
      'Job No': 'J106',
      'Contractor/ Main Supplier': 'Fluor',
      'Supplier': 'Flowserve',
      'Item': 'Control Valves',
      'Inspection Attended (From)': '2026-10-15',
      'Inspection Attended(Upto)': '2026-10-15',
      'Review dates': '2026-10-15',
      'QAP appl.': '',
      'No. of Days': 1.0,
    },
  ];
  const resP6 = ExcelService.analyzeJob('J106', '2026-10', [], mockMapping1, rowsP6, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP6.inspection, 8, 'Point 6: Inspection = 8 MH (Inspection priority)');
  assertEqual(resP6.others, 0, 'Point 6: Others = 0 MH');
  assert(resP6.warnings.some((w) => w.toLowerCase().includes('overlap') || w.toLowerCase().includes('priority')), 'Point 6: Conflict flagged when inspection & Review dates both present');

  // POINT 7: No inspection, no QAP, no Review dates -> 0 contribution (NO_ACTIVITY)
  const rowsP7 = [
    {
      'Job No': 'J107',
      'Contractor/ Main Supplier': 'Technip',
      'Supplier': 'BHEL',
      'Item': 'Turbine',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '',
      'QAP appl.': '',
      'No. of Days': 1.0,
    },
  ];
  const resP7 = ExcelService.analyzeJob('J107', '2026-10', [], mockMapping1, rowsP7, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP7.inspection, 0, 'Point 7: Inspection = 0 MH');
  assertEqual(resP7.others, 0, 'Point 7: Others = 0 MH');
  assertEqual(resP7.sourceCallsExcel2[0]?.status, 'NO_ACTIVITY', 'Point 7: Status is NO_ACTIVITY');

  // POINT 8: Decimal Number of Days (0.5, 1.5, 0.25) preserved exactly and never multiplied by 8 for Others
  const rowsP8 = [
    {
      'Job No': 'J108',
      'Contractor/ Main Supplier': 'L&T',
      'Supplier': 'Micon',
      'Item': 'Valves',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '2026-10-22',
      'QAP appl.': '',
      'No. of Days': 0.25,
    },
  ];
  const resP8 = ExcelService.analyzeJob('J108', '2026-10', [], mockMapping1, rowsP8, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP8.others, 0.25, 'Point 8: Decimal 0.25 preserved exactly in Others');

  // POINT 9: Multiple eligible records for one job -> aggregated correctly
  const rowsP9 = [
    {
      'Job No': 'J109',
      'Contractor/ Main Supplier': 'Main Contractor A',
      'Supplier': 'Vendor X',
      'Item': 'Motors',
      'Inspection Attended (From)': '2026-10-07',
      'Inspection Attended(Upto)': '2026-10-10',
      'Review dates': '',
      'QAP appl.': '',
      'No. of Days': 4.0, // 4 * 8 = 32 MH
    },
    {
      'Job No': 'J109',
      'Contractor/ Main Supplier': 'Main Contractor A',
      'Supplier': 'Vendor Y',
      'Item': 'Cables',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '',
      'QAP appl.': '2026-10-18',
      'No. of Days': 1.0, // 1 MH
    },
    {
      'Job No': 'J109',
      'Contractor/ Main Supplier': '',
      'Supplier': 'Vendor Z',
      'Item': 'Transformers',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '2026-10-25',
      'QAP appl.': '',
      'No. of Days': 0.5, // 0.5 MH
    },
  ];
  const resP9 = ExcelService.analyzeJob('J109', '2026-10', [], mockMapping1, rowsP9, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP9.inspection, 32, 'Point 9: Aggregated Inspection = 32 MH');
  assertEqual(resP9.others, 1.5, 'Point 9: Aggregated Others = 1.0 + 0.5 = 1.5 MH');
  assertEqual(resP9.total, 33.5, 'Point 9: Aggregated Total = 33.5 MH');

  // POINT 13: Historical month records excluded from calculations and remarks
  const rowsP13 = [
    {
      'Job No': 'J113',
      'Contractor/ Main Supplier': 'Historical Ctr',
      'Supplier': 'Historical Sup',
      'Item': 'Historical Item',
      'Inspection Attended (From)': '2025-05-10',
      'Inspection Attended(Upto)': '2025-05-12',
      'Review dates': '',
      'QAP appl.': '',
      'No. of Days': 3.0,
    },
  ];
  const resP13 = ExcelService.analyzeJob('J113', '2026-10', [], mockMapping1, rowsP13, mockMapping2, [], mockMapping3, 0);
  assertEqual(resP13.inspection, 0, 'Point 13: Historical inspection excluded from 2026-10');
  assertEqual(resP13.others, 0, 'Point 13: Historical others excluded from 2026-10');
  assertEqual(resP13.sourceCallsExcel2[0]?.eligibility, 'Excluded', 'Point 13: Historical record marked Excluded');

  // POINT 14 & 15: Authoritative Job Discovery (J1 UNION J2)
  const excel1Jobs = [{ 'Job No': 'B114', 'FOI Number': 'FOI-114', 'Balance Quantity': 2 }];
  const excel2Jobs = [
    {
      'Job No': 'B115',
      'FOI Number': 'FOI-115',
      'Inspection Attended (From)': '2026-10-02',
      'Inspection Attended(Upto)': '2026-10-02',
      'No. of Days': 1.0,
    },
    {
      'Job No': 'B999',
      'FOI Number': 'FOI-999',
      'Inspection Attended (From)': '2025-01-01',
      'Inspection Attended(Upto)': '2025-01-02',
      'No. of Days': 2.0,
    },
  ];

  const wb1Recon = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb1Recon, XLSX.utils.json_to_sheet(excel1Jobs), 'Sheet1');
  const buf1Recon = XLSX.write(wb1Recon, { type: 'buffer', bookType: 'xlsx' });

  const wb2Recon = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb2Recon, XLSX.utils.json_to_sheet(excel2Jobs), 'Sheet1');
  const buf2Recon = XLSX.write(wb2Recon, { type: 'buffer', bookType: 'xlsx' });

  const wb3Recon = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb3Recon, XLSX.utils.json_to_sheet([{ 'Job No': 'B114', 'FOI Number': 'FOI-114' }]), 'Sheet1');
  const buf3Recon = XLSX.write(wb3Recon, { type: 'buffer', bookType: 'xlsx' });

  const reconTest = ExcelService.reconcileJobs(
    buf1Recon,
    mockMapping1,
    buf2Recon,
    mockMapping2,
    buf3Recon,
    mockMapping3,
    '2026-10'
  );
  const discoveredJobNos = reconTest.jobs.map((j) => j.jobNumber);
  assert(discoveredJobNos.includes('B114'), 'Point 14: Excel 1 job included');
  assert(discoveredJobNos.includes('B115'), 'Point 14: PM Call Logs current-month job included');
  assert(discoveredJobNos.includes('B999'), 'Point 15: PM Call Logs job B999 is discovered even with out-of-month calls');
  const b999Recon = reconTest.jobs.find((j) => j.jobNumber === 'B999');
  assertEqual(
    b999Recon?.excel2EligibilityStatus,
    'No Eligible Calls',
    'Point 15: Out-of-month Excel 2 job is flagged as No Eligible Calls'
  );

  // POINT 16: Existing Excel 1 rules (Orders for FD strict logic & Expediting formula)
  const rowsExcel1 = [
    { 'Job No': 'J116', 'Balance Quantity': 3, 'OCS Date': '', 'Head RPO': '' }, // Running Order (Balance > 0)
    { 'Job No': 'J116', 'Balance Quantity': 0, 'OCS Date': '2026-10-12', 'Head RPO': '' }, // OCS Done (in month)
    { 'Job No': 'J116', 'Balance Quantity': 0, 'OCS Date': '', 'Head RPO': '' }, // Orders for FD (Balance = 0, empty OCS Date, blank Head RPO)
  ];
  const resP16 = ExcelService.analyzeJob('J116', '2026-10', rowsExcel1, mockMapping1, [], mockMapping2, [], mockMapping3, 0);
  assertEqual(resP16.runningOrders, 1, 'Point 16: Running Orders = 1');
  assertEqual(resP16.ocsDone, 1, 'Point 16: OCS Done = 1');
  assertEqual(resP16.fd, 1, 'Point 16: Orders for FD = 1 (Balance 0, OCS Date empty, Head RPO blank)');
  assertEqual(resP16.expediting, 4, 'Point 16: Expediting = 2 × (1 + 1) = 4 MH');

  // POINT 21: Scheduled Inspection Date (From)/(Upto) present while Attended Inspection & QAP absent -> Review Date STILL counts in Others
  const rowsScheduledOnly = [
    {
      'Job No': 'B957',
      'Contractor/ Main Supplier': 'Megha(Pkg09)',
      'Supplier': 'Micon',
      'Item': 'Valves',
      'Inspection Date (From)': '2026-10-01',
      'Inspection Date(Upto)': '2026-10-01',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '2026-10-01',
      'QAP appl.': '-',
      'No. of Days': 0.5,
    },
    {
      'Job No': 'B957',
      'Contractor/ Main Supplier': 'Megha(Pkg09)',
      'Supplier': 'Micon',
      'Item': 'Valves',
      'Inspection Date (From)': '2026-09-10',
      'Inspection Date(Upto)': '2026-09-10',
      'Inspection Attended (From)': '',
      'Inspection Attended(Upto)': '',
      'Review dates': '2026-10-22',
      'QAP appl.': 'N/A',
      'No. of Days': 0.5,
    },
  ];
  const resSched = ExcelService.analyzeJob('B957', '2026-10', [], mockMapping1, rowsScheduledOnly, mockMapping2, [], mockMapping3, 0);
  assertEqual(resSched.inspection, 0, 'Point 21: Scheduled call dates without Attended dates give 0 Inspection MH');
  assertEqual(resSched.others, 1.0, 'Point 21: Review dates counted in Others (0.5 + 0.5 = 1.0 MH) despite scheduled dates and "-"/"N/A" QAP');
  const elig0 = ExcelService.evaluateExcel2RowEligibility(rowsScheduledOnly[0], mockMapping2, '2026-10');
  assertEqual(elig0.type, 'REVIEW', 'Point 21: evaluateExcel2RowEligibility classifies scheduled-only + Review row as REVIEW');
  assertEqual(elig0.computedMh, 0.5, 'Point 21: evaluateExcel2RowEligibility computes 0.5 MH');

  // POINT 22: Month-boundary spanning inspections preserve full authoritative No. of Days × 8 MH (no pro-rating)
  const sepOctSpan = EilDateParser.evaluateInspectionDates('28 Sep 26', '1 Oct 26', '2026-10', 4);
  assert(sepOctSpan.isIncluded, 'Point 22: 28 Sep 26 -> 1 Oct 26 included in 2026-10');
  assertEqual(sepOctSpan.activeDays, 4, 'Point 22: Full 4 days preserved for 28 Sep 26 -> 1 Oct 26 (no pro-rating)');
  assertEqual(sepOctSpan.status, 'FULL', 'Point 22: Status is FULL for month-boundary inspection');

  const octNovSpan = EilDateParser.evaluateInspectionDates('30 Oct 26', '2 Nov 26', '2026-10', 4);
  assert(octNovSpan.isIncluded, 'Point 22: 30 Oct 26 -> 2 Nov 26 included in 2026-10');
  assertEqual(octNovSpan.activeDays, 4, 'Point 22: Full 4 days preserved for 30 Oct 26 -> 2 Nov 26');

  const rowsB895Regression = [
    {
      'Job No': 'B895',
      'S.No': 1824,
      'Contractor/ Main Supplier': 'Toyo',
      'Supplier': 'Schneider',
      'Item': 'Sw Bds',
      'Inspection Attended (From)': '28 Sep 26',
      'Inspection Attended(Upto)': '1 Oct 26',
      'Review dates': '-',
      'QAP appl.': '-',
      'No. of Days': 4,
    },
    {
      'Job No': 'B895',
      'S.No': 1851,
      'Contractor/ Main Supplier': 'Toyo',
      'Supplier': 'Belgaum Aqua',
      'Item': 'Valves',
      'Inspection Attended (From)': '15 Oct 26',
      'Inspection Attended(Upto)': '-',
      'Review dates': '-',
      'QAP appl.': '-',
      'No. of Days': 1,
    },
  ];
  const resB895 = ExcelService.analyzeJob('B895', '2026-10', [], mockMapping1, rowsB895Regression, mockMapping2, [], mockMapping3, 0);
  assertEqual(resB895.inspection, 40, 'Point 22: B895 Call #1824 (4d × 8 = 32) + Call #1851 (1d × 8 = 8) = 40 MH');
  assertEqual(resB895.sourceCallsExcel2[0]?.computedMh, 32, 'Point 22: Call #1824 computedMh is 32 MH (4 × 8)');
  assertEqual(resB895.sourceCallsExcel2[1]?.computedMh, 8, 'Point 22: Call #1851 computedMh is 8 MH (1 × 8)');

  const b795Elig = ExcelService.evaluateExcel2RowEligibility(
    {
      'Job No': 'B795',
      'Inspection Attended (From)': '30-Sep-26',
      'Inspection Attended(Upto)': '1-Oct-26',
      'No. of Days': 2,
    },
    mockMapping2,
    '2026-10'
  );
  assertEqual(b795Elig.type, 'INSPECTION', 'Point 22: B795 30-Sep-26 -> 1-Oct-26 classified as INSPECTION');
  assertEqual(b795Elig.days, 2, 'Point 22: B795 full 2 days preserved');
  assertEqual(b795Elig.computedMh, 16, 'Point 22: B795 computedMh is 16 MH (2 × 8)');
}

// ============================================================================
// 3. EXCEL 3 OUTPUT GENERATION, REMARKS (POINTS 10, 11, 12, 17, 18, 19, 20)
// ============================================================================
console.log('\n[3] Excel 3 Output Workbook Generation & Formatted Remarks Verification:');
async function testExcel3Generation() {
  const wb3Test = XLSX.utils.book_new();
  const ws3TestData = [
    ['ENGINEERS INDIA LIMITED - MONTHLY MANHOUR AUDIT & BILLING SHEET'],
    ['Month: August 2026', 'Template Version: TEST'],
    [],
    [
      'S.No',
      'Job No',
      'FOI Number',
      'No. of Running orders',
      'Orders for FD f/up',
      'OCS done',
      'Exp.',
      'Inspn',
      'Others',
      'Meeting',
      'Total',
      '*Others/ Remarks',
    ],
    [1, 'B269', 'FOI-2691', '', '', '', '', '', '', '', '', ''],
    ['', 'Leave', '', '', '', '', '', '', '', 8, 8, 'Annual Leave'],
    ['', 'Total', '', '', '', '', '', '', '', '', '', 'Template Total'],
  ];
  XLSX.utils.book_append_sheet(wb3Test, XLSX.utils.aoa_to_sheet(ws3TestData), 'Manhour_Audit_Master');
  const excel3TestBuf = XLSX.write(wb3Test, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  const i3 = ExcelService.parseWorkbookBuffer(excel3TestBuf, 'TEST_MASTER_TEMPLATE.xlsx', 'excel3');
  const m3 = ExcelService.autoMapHeaders('excel3', i3.sheets[0]);

  // Create an approved review object for Job B269 with multiple calls including missing contractor
  const approvedReviews: Record<string, any> = {
    'B269': {
      jobNumber: 'B269',
      foiNumber: 'FOI-2691',
      origin: 'Both',
      runningOrders: 1,
      fd: 0,
      ocsDone: 1,
      expediting: 4,
      inspection: 16,
      others: 1.5,
      meeting: 0,
      total: 21.5,
      approvalStatus: 'APPROVED',
      isOverridden: false,
      sourceCallsExcel2: [
        {
          callNo: 1,
          contractor: 'Larsen & Toubro',
          vendor: 'Kirloskar Brothers Ltd',
          itemDescription: 'Centrifugal Process Pump',
          numberOfDays: 2.0,
          eligibility: 'Eligible',
          status: 'INCLUDED_INSPECTION',
        },
        {
          callNo: 2,
          contractor: 'Larsen & Toubro',
          vendor: 'Sulzer Pumps India',
          itemDescription: 'Mechanical Seals & Spares',
          numberOfDays: 0.5,
          eligibility: 'Eligible',
          status: 'INCLUDED_QAP',
        },
        {
          callNo: 21,
          contractor: 'larsen & toubro',
          vendor: 'Sulzer Pumps India',
          itemDescription: 'Mechanical Seals & Spares',
          numberOfDays: 0.5,
          eligibility: 'Eligible',
          status: 'INCLUDED_REVIEW',
        },
        {
          callNo: 3,
          contractor: '', // Intentionally blank to test 'Not Available'
          vendor: 'EagleBurgmann',
          itemDescription: 'Gaskets',
          numberOfDays: 0.5,
          eligibility: 'Eligible',
          status: 'INCLUDED_REVIEW',
        },
        {
          callNo: 4,
          contractor: 'Old Contractor',
          vendor: 'Old Vendor',
          itemDescription: 'Old Item',
          numberOfDays: 2.0,
          eligibility: 'Excluded', // Excluded call from historical period
          status: 'EXCLUDED_DATES',
        },
      ],
    },
    'G660': {
      jobNumber: 'G660',
      foiNumber: 'FOI-6601',
      origin: 'PM Call Logs',
      runningOrders: 0,
      fd: 0,
      ocsDone: 0,
      expediting: 0,
      inspection: 16,
      others: 0,
      meeting: 2,
      total: 18,
      approvalStatus: 'APPROVED',
      isOverridden: false,
      sourceCallsExcel2: [
        {
          callNo: 10,
          contractor: 'Samsung Engineering',
          vendor: 'Technip Energies',
          itemDescription: 'Furnace Burners',
          numberOfDays: 2.0,
          eligibility: 'Eligible',
          status: 'INCLUDED_INSPECTION',
        },
      ],
    },
  };

  const genResult = await ExcelService.generateOutputWorkbook(
    excel3TestBuf,
    m3,
    approvedReviews,
    '2026-08'
  );

  assert(genResult.buffer.length > 0, 'Point 20: Output buffer generated successfully');
  assertEqual(genResult.report.status, 'PASS', 'Point 20: Output report status is PASS');

  // Physically inspect the generated ExcelJS workbook
  const verifyWb = new ExcelJS.Workbook();
  await verifyWb.xlsx.load(Buffer.from(genResult.buffer) as any);

  const mainSheet = verifyWb.worksheets[0];
  assert(mainSheet !== undefined, 'Point 20: Main output worksheet exists');

  // Verify headers: 13 columns (FOI Number omitted, Assigned WH + Shortfall added beside Total)
  const headerRow = mainSheet.getRow(3);
  assertEqual(headerRow.getCell(1).value, 'S.No', 'Point 18: Col 1 is S.No');
  assertEqual(headerRow.getCell(2).value, 'Job No', 'Point 18: Col 2 is Job No');
  assertEqual(headerRow.getCell(3).value, 'No. of Running orders', 'Col 3 is No. of Running orders (FOI Number omitted)');
  assertEqual(headerRow.getCell(4).value, 'Orders for FD f/up', 'Col 4 is Orders for FD f/up');
  assertEqual(headerRow.getCell(5).value, 'OCS done', 'Col 5 is OCS done');
  assertEqual(headerRow.getCell(6).value, 'Exp.', 'Col 6 is Exp.');
  assertEqual(headerRow.getCell(7).value, 'Inspn', 'Col 7 is Inspn');
  assertEqual(headerRow.getCell(8).value, 'Others', 'Col 8 is Others');
  assertEqual(headerRow.getCell(9).value, 'Meeting', 'Col 9 is Meeting');
  assertEqual(headerRow.getCell(10).value, 'Total', 'Col 10 is Total');
  assertEqual(headerRow.getCell(11).value, 'Assigned WH (Working hours)', 'Col 11 is Assigned WH (Working hours)');
  assertEqual(headerRow.getCell(12).value, 'Shortfall', 'Col 12 is Shortfall');
  assertEqual(headerRow.getCell(13).value, '*Others/ Remarks', 'Point 10: Col 13 is *Others/ Remarks');
  assertEqual(headerRow.getCell(14).value, null, 'Output sheet has 13 columns total (no trailing Col 14)');

  // Check row 4 (B269)
  const r4 = mainSheet.getRow(4);
  assertEqual(r4.getCell(1).value, 1, 'Row 4 S.No is 1');
  assertEqual(r4.getCell(2).value, 'B269', 'Row 4 Job No is B269');
  assertEqual(r4.getCell(6).value, 4, 'Row 4 Expediting is 4');
  assertEqual(r4.getCell(7).value, 16, 'Row 4 Inspection is 16');
  assertEqual(r4.getCell(8).value, 1.5, 'Row 4 Others is 1.5');
  const r4Formula = (r4.getCell(10).value as any)?.formula;
  assertEqual(r4Formula, 'F4+G4+H4+I4', 'Point 17: Row 4 Total has live formula =F4+G4+H4+I4');
  assertEqual(r4.getCell(11).value, null, 'Row 4 Assigned WH is blank when unassigned');
  assertEqual(
    (r4.getCell(12).value as any)?.formula,
    'IF(ISNUMBER(K4),K4-J4,"")',
    'Row 4 Shortfall has live formula =IF(ISNUMBER(K4),K4-J4,"")'
  );
  assertEqual((r4.getCell(12).value as any)?.result ?? '', '', 'Row 4 Shortfall result is blank when Assigned WH is blank');

  // Check Column 13 (*Others/ Remarks) for B269: Short-form non-zero summary + merged QAP/Review lines
  const r4Remarks = String(r4.getCell(13).value ?? '');
  const r4RemarksLines = r4Remarks.split('\n');

  assertEqual(
    r4RemarksLines.length,
    3,
    'Point 10: 1 short-form non-zero summary line + 2 merged Others lines appear in Column 13'
  );
  assertEqual(
    r4RemarksLines[0],
    'RO: 1 | OCS: 1 | Exp: 4 MH | Inspn: 16 MH | Others: 1.5 MH | Total: 21.5 MH',
    'Point 10: First line contains concise non-zero summary omitting empty/zero fields (FD, Mtg omitted)'
  );

  // POINT 11: Exact format Contractor: ... | Supplier: ... | Item: ... | Days: ... (0.5 + 0.5 = 1)
  assertEqual(
    r4RemarksLines[1],
    'Contractor: Larsen & Toubro | Supplier: Sulzer Pumps India | Item: Mechanical Seals & Spares | Days: 1',
    'Point 11: Merged QAP+Review entry sums Days (0.5 + 0.5 = 1) without duplicating Contractor/Supplier/Item'
  );

  // POINT 12: Missing Contractor displays 'Not Available'
  assertEqual(
    r4RemarksLines[2],
    'Contractor: Not Available | Supplier: EagleBurgmann | Item: Gaskets | Days: 0.5',
    'Point 12: Call 3 with blank contractor displays "Contractor: Not Available"'
  );

  // Check text wrap and dynamic row height on Row 4
  assert(r4.getCell(13).alignment?.wrapText === true, 'Point 20: Cell 13 has wrapText enabled');
  assert((r4.height ?? 0) >= 35, `Point 20: Row 4 height is dynamically adjusted (height: ${r4.height})`);

  // Check Column 13 width
  const col13 = mainSheet.getColumn(13);
  assert((col13.width ?? 0) >= 50, `Point 20: Column 13 width is expanded (width: ${col13.width})`);

  // Check row 5 (G660 - Inspection + Meeting, no Others calls -> concise non-zero summary only, no call boilerplate)
  const r5 = mainSheet.getRow(5);
  assertEqual(r5.getCell(1).value, 2, 'Row 5 S.No is 2');
  assertEqual(r5.getCell(2).value, 'G660', 'Row 5 Job No is G660');
  assertEqual(
    String(r5.getCell(13).value ?? ''),
    'Inspn: 16 MH | Mtg: 2 MH | Total: 18 MH',
    'Point 11: Row 5 G660 shows only non-zero short summary without zero fields or inspection call boilerplate'
  );

  // Check row 6 (Leave row)
  const r6 = mainSheet.getRow(6);
  assertEqual(r6.getCell(2).value, 'Leave', 'Point 19: Row 6 is Leave row');
  assertEqual(r6.getCell(9).value, 8, 'Point 19: Row 6 Meeting (Leave) is 8');
  assertEqual(r6.getCell(13).value, 'Annual Leave', 'Point 19: Row 6 Remarks is Annual Leave');

  // Check row 7 (TOTAL row)
  const r7 = mainSheet.getRow(7);
  assertEqual(r7.getCell(2).value, 'TOTAL', 'Point 19: Row 7 is TOTAL row');
  const sumExpFormula = (r7.getCell(6).value as any)?.formula;
  assertEqual(sumExpFormula, 'SUM(F4:F6)', 'Point 19: TOTAL row has live formula SUM(F4:F6) summing jobs + Leave');
  assertEqual((r7.getCell(11).value as any)?.formula, 'SUM(K4:K6)', 'TOTAL row sums Assigned WH column K');
  assertEqual((r7.getCell(12).value as any)?.formula, 'SUM(L4:L6)', 'TOTAL row sums Shortfall column L');

  // Check EIL_Audit_Trail sheet
  const auditSheet = verifyWb.getWorksheet('EIL_Audit_Trail');
  assert(auditSheet !== undefined, 'Point 20: EIL_Audit_Trail sheet exists and is appended');
  const auditHeaderValues: string[] = [];
  auditSheet!.getRow(10).eachCell((cell) => auditHeaderValues.push(String(cell.value ?? '')));
  assert(!auditHeaderValues.includes('FOI Number'), 'Audit sheet omits FOI Number column');
  assert(auditHeaderValues.includes('Assigned WH (Working hours)'), 'Audit sheet includes Assigned WH column');
  assert(auditHeaderValues.includes('Shortfall'), 'Audit sheet includes Shortfall column');
}

async function testStorageLifecycle() {
  console.log('\n[4] Storage Empty Startup, Workbook Replacement & Review-Only Saved Projects:');
  ProjectStorage.init();
  const initialWb = ProjectStorage.getWorkbooksState();
  assertEqual(initialWb.excel1, null, 'Startup: excel1 is null');
  assertEqual(initialWb.excel2, null, 'Startup: excel2 is null');
  assertEqual(initialWb.excel3, null, 'Startup: excel3 is null');

  const wbA = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wbA, XLSX.utils.aoa_to_sheet([['Job No', 'Balance Quantity', 'OCS Date'], ['B100', 1, '']]), 'Sheet1');
  const bufA = XLSX.write(wbA, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

  const wbB = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wbB, XLSX.utils.aoa_to_sheet([['Job No', 'Balance Quantity', 'OCS Date'], ['B200', 2, ''], ['B201', 3, '']]), 'Sheet1');
  const bufB = XLSX.write(wbB, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

  const mA = ProjectStorage.saveUploadedWorkbook('excel1', 'first.xlsx', bufA);
  assertEqual(mA.fileName, 'first.xlsx', 'Upload: first.xlsx saved');

  const mB = ProjectStorage.saveUploadedWorkbook('excel1', 'replacement.xlsx', bufB);
  assertEqual(mB.fileName, 'replacement.xlsx', 'Replace: replacement.xlsx overwrote first.xlsx');
  assertEqual(ProjectStorage.getWorkbooksState().excel1?.fileName, 'replacement.xlsx', 'Replace: active state reflects replacement.xlsx');
  assertEqual(mB.sheets[0].rowCount, 2, 'Replace: replacement.xlsx rowCount is 2');

  // Guard: saving before Step 3 review items exist throws cleanly
  let threwBeforeStep3 = false;
  try {
    ProjectStorage.saveProject('Too Early');
  } catch {
    threwBeforeStep3 = true;
  }
  assert(threwBeforeStep3, 'Review-Only Save: Rejects saving before Step 3 review items are calculated');

  // Run analysis for B200 & B201 and set Assigned WH on B200 (Assigned 10 vs Total 2 -> Shortfall 8)
  ProjectStorage.runRuleAnalysis(['B200', 'B201']);
  const updatedB200 = ProjectStorage.updateReviewItem('B200', { assignedWh: 10 });
  assertEqual(updatedB200.assignedWh, 10, 'Assigned WH: Stored 10 on B200');
  assertEqual(updatedB200.shortfall, 8, 'Shortfall: B200 computes Assigned WH (10) - Total (2) = 8');

  const reviewB201 = ProjectStorage.getReviewItems()['B201'];
  assertEqual(reviewB201.assignedWh, null, 'Assigned WH: B201 stays null when unassigned');
  assertEqual(reviewB201.shortfall, null, 'Shortfall: B201 stays null when Assigned WH is blank');

  // Save Review-Only Snapshot (captures final review page + date + name, NOT raw Step 1 files)
  const saved = ProjectStorage.saveProject('Nov Review Draft', 'Final table snapshot');
  assertEqual(saved.snapshotType, 'REVIEW_ONLY', 'Review-Only Save: snapshotType is REVIEW_ONLY');
  assertEqual(saved.currentStep, 3, 'Review-Only Save: currentStep is 3');
  assert(Boolean(saved.savedAt), 'Review-Only Save: savedAt date is recorded');
  assertEqual(saved.workbooksState.excel1, null, 'Review-Only Save: raw Step 1 workbook is NOT stored');
  assertEqual(saved.totalAssignedWh, 10, 'Review-Only Save: totalAssignedWh summarized cleanly');
  assertEqual(saved.totalShortfall, 8, 'Review-Only Save: totalShortfall summarized cleanly');

  // Rename Saved Project anytime
  const renamed = ProjectStorage.renameProject(saved.id, 'Nov Review Final v2');
  assert(renamed !== null, 'Rename Project: returns updated snapshot');
  assertEqual(renamed?.name, 'Nov Review Final v2', 'Rename Project: updated name persisted');

  // Reset workspace and reload snapshot -> opens straight to Step 3 with Assigned WH & Shortfall intact and downloadable Excel
  ProjectStorage.resetAllWorkbooks();
  assertEqual(ProjectStorage.getWorkbooksState().excel1, null, 'Reset: excel1 cleared after resetAllWorkbooks');

  const restored = ProjectStorage.loadProject(saved.id);
  assert(restored !== null, 'Saved Project: loadProject restores review-only snapshot after reset');
  assertEqual(restored?.name, 'Nov Review Final v2', 'Saved Project: loaded snapshot reflects renamed title');
  assertEqual(ProjectStorage.getWorkbooksState().excel1, null, 'Saved Project: Step 1 uploads remain empty (review-only)');
  assertEqual(ProjectStorage.getReviewItems()['B200']?.assignedWh, 10, 'Saved Project: B200 Assigned WH restored');
  assertEqual(ProjectStorage.getReviewItems()['B200']?.shortfall, 8, 'Saved Project: B200 Shortfall restored');

  const generatedFromSnapshot = await ProjectStorage.generateOutput();
  assertEqual(generatedFromSnapshot.report.status, 'PASS', 'Saved Project: generates downloadable Excel standalone without Step 1 workbooks');

  // Clean up test data
  ProjectStorage.deleteProject(saved.id);
  ProjectStorage.resetAllWorkbooks();
}

async function testTimezoneAndStrictSelection() {
  console.log('\n[5] Timezone Month Auto-Selection, Unchecked Default, Strict Job Exclusion & Uint8Array Engine:');

  // 5a. Timezone rollover boundary: 2026-10-31T20:00:00Z is Nov 1 in Asia/Kolkata (+05:30) and Oct 31 in America/Los_Angeles (-07:00)
  const boundaryDate = new Date('2026-10-31T20:00:00Z');
  assertEqual(
    getCurrentMonthInTimeZone('Asia/Kolkata', boundaryDate),
    '2026-11',
    'Timezone: Asia/Kolkata resolves 2026-10-31T20:00:00Z to 2026-11'
  );
  assertEqual(
    getCurrentMonthInTimeZone('America/Los_Angeles', boundaryDate),
    '2026-10',
    'Timezone: America/Los_Angeles resolves 2026-10-31T20:00:00Z to 2026-10'
  );

  // Build 3 independent workbooks with overlapping & unique jobs: B100 (selected), B200 (unselected), B300 (unselected)
  const wb1 = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    wb1,
    XLSX.utils.aoa_to_sheet([
      ['Job No', 'FOI Number', 'PO Number', 'Balance Quantity', 'OCS Date', 'Status'],
      ['B100', 'FOI-100', 'PO-1', 10, '10-Aug-2026', 'Running'],
      ['B200', 'FOI-200', 'PO-2', 5, '12-Aug-2026', 'Running'],
    ]),
    'Consolidated'
  );
  const u8Wb1 = new Uint8Array(XLSX.write(wb1, { type: 'array', bookType: 'xlsx' }));

  const wb2 = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    wb2,
    XLSX.utils.aoa_to_sheet([
      ['Call No', 'Job No', 'FOI Number', 'Inspection Attended From', 'Inspection Attended Upto', 'No. of Days', 'QAP Appl.', 'Contractor', 'Supplier', 'Item Description'],
      [1, 'B100', 'FOI-100', '05-Aug-2026', '06-Aug-2026', 2, '', 'L&T', 'BHEL', 'Pump'],
      [2, 'B300', 'FOI-300', '07-Aug-2026', '08-Aug-2026', 3, '', 'Toyo', 'Kirloskar', 'Valve'],
    ]),
    'Calls'
  );
  const u8Wb2 = new Uint8Array(XLSX.write(wb2, { type: 'array', bookType: 'xlsx' }));

  const wb3 = new ExcelJS.Workbook();
  const ws3 = wb3.addWorksheet('Master');
  ws3.addRow(['EIL MANHOUR STATEMENT']);
  ws3.addRow(['Month: Aug-2026']);
  ws3.addRow([
    'S.No', 'Job No', 'FOI Number', 'No. of Running orders', 'Orders for FD f/up',
    'OCS done', 'Exp.', 'Inspn', 'Others', 'Meeting', 'Total', '*Others/ Remarks',
  ]);
  ws3.addRow([1, 'B100', 'FOI-100', 0, 0, 0, 0, 0, 0, 0, 0, '']);
  ws3.addRow([2, 'B200', 'FOI-200', 0, 0, 0, 0, 0, 0, 0, 0, 'Should Not Appear']);
  ws3.addRow([3, 'B300', 'FOI-300', 0, 0, 0, 0, 0, 0, 0, 0, 'Also Excluded']);
  ws3.addRow(['', 'TOTAL', '', 0, 0, 0, 0, 0, 0, 0, 0, '']);
  const u8Wb3 = new Uint8Array(await wb3.xlsx.writeBuffer());

  // 5b. Uint8Array compatibility + default unchecked in ExcelService.reconcileJobs
  const parsed1 = ExcelService.parseWorkbookBuffer(u8Wb1, 'e1.xlsx', 'excel1');
  const parsed2 = ExcelService.parseWorkbookBuffer(u8Wb2, 'e2.xlsx', 'excel2');
  const parsed3 = ExcelService.parseWorkbookBuffer(u8Wb3, 'e3.xlsx', 'excel3');
  assertEqual(
    parsed1.validationStatus !== 'ERROR' && parsed2.validationStatus !== 'ERROR' && parsed3.validationStatus !== 'ERROR',
    true,
    'Uint8Array: All 3 workbooks parse cleanly'
  );

  const map1 = ExcelService.generateDefaultMapping('excel1', parsed1.sheets[0]);
  const map2 = ExcelService.generateDefaultMapping('excel2', parsed2.sheets[0]);
  const map3 = ExcelService.generateDefaultMapping('excel3', parsed3.sheets[0]);

  const reconDirect = ExcelService.reconcileJobs(
    u8Wb1,
    map1,
    u8Wb2,
    map2,
    u8Wb3,
    map3,
    '2026-08'
  );
  assertEqual(reconDirect.jobs.length, 3, 'Reconcile: Discovers all 3 independent jobs (B100, B200, B300)');
  assert(
    reconDirect.jobs.every((j) => j.selected === false),
    'Step 3 Default: Every reconciled job starts unchecked (selected === false)'
  );

  // 5c. Strict storage flow: reject empty selection, exclude unselected jobs from analysis, review, and Excel 3 output
  ProjectStorage.resetAllWorkbooks();
  ProjectStorage.setEvaluationMonth('2026-08');
  ProjectStorage.saveUploadedWorkbook('excel1', 'e1.xlsx', Buffer.from(u8Wb1));
  ProjectStorage.saveUploadedWorkbook('excel2', 'e2.xlsx', Buffer.from(u8Wb2));
  ProjectStorage.saveUploadedWorkbook('excel3', 'e3.xlsx', Buffer.from(u8Wb3));

  const storageRecon = ProjectStorage.reconcileJobs('2026-08');
  assertEqual(ProjectStorage.getSessionState().selectedJobs.length, 0, 'Storage: Selected jobs list is empty by default after reconciliation');
  assert(storageRecon.jobs.every((j) => j.selected === false), 'Storage: Reconciled jobs start unchecked');

  let threwOnEmpty = false;
  try {
    ProjectStorage.runRuleAnalysis([]);
  } catch {
    threwOnEmpty = true;
  }
  assert(threwOnEmpty, 'Strict Scope: runRuleAnalysis([]) throws instead of silently evaluating all jobs');

  // Select ONLY B100 (excluding B200 from Excel 1/3 and B300 from Excel 2/3)
  const calcs = ProjectStorage.runRuleAnalysis(['B100']);
  assertEqual(Object.keys(calcs).length, 1, 'Strict Scope: Rule analysis evaluates ONLY selected job B100');
  assertEqual(Object.keys(calcs)[0], 'B100', 'Strict Scope: Analyzed job is B100');
  assertEqual(Object.keys(ProjectStorage.getReviewItems()).join(','), 'B100', 'Strict Scope: Review items contain ONLY B100');

  ProjectStorage.approveAllReviews();
  await ProjectStorage.generateOutput();
  const outBuf = ProjectStorage.getOutputBuffer();
  assert(outBuf !== null && outBuf.length > 0, 'Strict Excel 3: Output buffer generated');
  const outWb = new ExcelJS.Workbook();
  await outWb.xlsx.load(outBuf! as any);
  const outMain = outWb.worksheets[0];
  const outputJobNos: string[] = [];
  outMain.eachRow((row, rowNumber) => {
    if (rowNumber >= 4) {
      const val = String(row.getCell(2).value ?? '').trim();
      if (val) outputJobNos.push(val);
    }
  });
  assert(outputJobNos.includes('B100'), 'Strict Excel 3: Selected job B100 is present in output sheet');
  assert(!outputJobNos.includes('B200'), 'Strict Excel 3: Unselected job B200 is completely excluded from output sheet');
  assert(!outputJobNos.includes('B300'), 'Strict Excel 3: Unselected job B300 is completely excluded from output sheet');

  const outAudit = outWb.getWorksheet('EIL_Audit_Trail');
  const auditJobNos: string[] = [];
  let auditFullText = '';
  outAudit?.eachRow((row) => {
    const col1 = String(row.getCell(1).value ?? '').trim();
    const col2 = String(row.getCell(2).value ?? '').trim();
    if (/^\d+$/.test(col1) && col2) {
      auditJobNos.push(col2);
    }
    row.eachCell((cell) => {
      auditFullText += ` ${String(cell.value ?? '')}`;
    });
  });
  assertEqual(auditJobNos.join(','), 'B100', 'Strict Excel 3: EIL_Audit_Trail table contains ONLY selected job B100');
  assert(!auditFullText.includes('B200') && !auditFullText.includes('B300'), 'Strict Excel 3: EIL_Audit_Trail has zero references to unselected B200/B300');

  // Clean up test data
  ProjectStorage.resetAllWorkbooks();
}

async function testOptionalExcel3AndFullExcel2Discovery() {
  console.log('\n[6] Optional Excel 3, Excel 2-Only Discovery & Direct 3-Step Export:');

  const wb1 = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    wb1,
    XLSX.utils.aoa_to_sheet([
      ['Job No', 'FOI Number', 'Balance Quantity', 'OCS Date'],
      ['C101', 'FOI-C1', 5, '10-Aug-2026'],
    ]),
    'Consolidated'
  );
  const buf1 = XLSX.write(wb1, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

  const wb2 = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    wb2,
    XLSX.utils.aoa_to_sheet([
      ['Call No', 'Job No', 'FOI Number', 'Inspection Attended From', 'Inspection Attended Upto', 'No. of Days', 'QAP Appl.', 'Contractor', 'Supplier', 'Item Description'],
      [1, 'C202', 'FOI-C2', '05-Aug-2026', '06-Aug-2026', 2, '', 'L&T', 'BHEL', 'Pump'],
      [2, 'C303', 'FOI-C3', '10-Jan-2025', '11-Jan-2025', 2, '', 'Toyo', 'Kirloskar', 'Valve'],
    ]),
    'Calls'
  );
  const buf2 = XLSX.write(wb2, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

  // 6a. Upload ONLY Excel 1 + Excel 2 (no Excel 3)
  ProjectStorage.resetAllWorkbooks();
  ProjectStorage.setEvaluationMonth('2026-08');
  ProjectStorage.saveUploadedWorkbook('excel1', 'consolidated.xlsx', buf1);
  ProjectStorage.saveUploadedWorkbook('excel2', 'calls.xlsx', buf2);

  const reconNoE3 = ProjectStorage.reconcileJobs('2026-08');
  const jobList = reconNoE3.jobs.map((j) => j.jobNumber);
  assert(jobList.includes('C101'), 'No Excel 3: Discovers Excel 1 job C101');
  assert(jobList.includes('C202'), 'No Excel 3: Discovers Excel 2 active-month job C202');
  assert(jobList.includes('C303'), 'No Excel 3: Discovers Excel 2 out-of-month job C303');

  // Analyze all 3 selected jobs without Excel 3
  const calcs = ProjectStorage.runRuleAnalysis(['C101', 'C202', 'C303']);
  assertEqual(calcs['C101']?.expediting, 2, 'No Excel 3: C101 expediting = 2 MH');
  assertEqual(calcs['C202']?.inspection, 16, 'No Excel 3: C202 inspection = 16 MH (2 days x 8)');
  assertEqual(calcs['C303']?.inspection, 0, 'No Excel 3: C303 historical call computes 0 MH in 2026-08');
  assertEqual(calcs['C303']?.total, 0, 'No Excel 3: C303 total = 0 MH in 2026-08');

  // Verify review items default to APPROVED (direct 1-click download without separate Approve step)
  const revs = ProjectStorage.getReviewItems();
  assertEqual(revs['C202']?.approvalStatus, 'APPROVED', 'Direct 3-Step: Review items default to APPROVED');

  // Generate output workbook WITHOUT Excel 3
  await ProjectStorage.generateOutput();
  const outBuf = ProjectStorage.getOutputBuffer();
  assert(outBuf !== null && outBuf.length > 0, 'No Excel 3: Standalone output workbook generated');

  const outWb = new ExcelJS.Workbook();
  await outWb.xlsx.load(outBuf! as any);
  const outJobs: string[] = [];
  outWb.worksheets[0].eachRow((row, rowNumber) => {
    if (rowNumber >= 4) {
      const v = String(row.getCell(2).value ?? '').trim();
      if (v && v !== 'Leave' && v !== 'TOTAL') outJobs.push(v);
    }
  });
  assertEqual(outJobs.join(','), 'C101,C202,C303', 'No Excel 3: Standalone output contains all 3 selected jobs');

  // 6b. Excel 2 ONLY (neither Excel 1 nor Excel 3 uploaded)
  ProjectStorage.resetAllWorkbooks();
  ProjectStorage.setEvaluationMonth('2026-08');
  ProjectStorage.saveUploadedWorkbook('excel2', 'calls_only.xlsx', buf2);
  const reconE2Only = ProjectStorage.reconcileJobs('2026-08');
  assertEqual(reconE2Only.jobs.map((j) => j.jobNumber).join(','), 'C202,C303', 'Excel 2 Only: Discovers C202 and C303');
  const calcsE2 = ProjectStorage.runRuleAnalysis(['C202']);
  assertEqual(calcsE2['C202']?.inspection, 16, 'Excel 2 Only: Calculates C202 inspection = 16 MH');
  await ProjectStorage.generateOutput();
  assert((ProjectStorage.getOutputBuffer()?.length ?? 0) > 0, 'Excel 2 Only: Standalone Excel export succeeds');

  // Clean up test data
  ProjectStorage.resetAllWorkbooks();
}

async function testExcel2DataFetchingAccuracy() {
  console.log('\n[7] Excel 2 Data Fetching Accuracy (US Date Serials, Auto-Mapping, Days, Placeholders & Month Detection):');

  // 7a. Excel native date cells with US short date format (m/d/yy) for days 1..12 (e.g., Nov 5, 2026 -> "11/5/26")
  // Previously raw:false emitted "11/5/26" which was misread as May 11, 2026 (0 MH)!
  const wbDates = new ExcelJS.Workbook();
  const wsDates = wbDates.addWorksheet('CallLogs');
  wsDates.addRow([
    'Job Name',
    'Call Notice Days',
    'Scheduled From Date',
    'Scheduled To Date',
    'QAP rev. request',
    'Job No',
    'Inspection\nAttended\n(From)',
    'Inspection\nAttended\n(Upto)',
    'Total No. of Days',
    'QAP Approval Date',
    'Review dates',
    'Contractor',
    'Supplier',
    'Item',
  ]);

  // Row 2: True Excel Date cells formatted as US m/d/yy for Nov 5 - Nov 6, 2026 with "2 days" string
  const r2 = wsDates.addRow([
    'Refinery Project',
    5,
    new Date(Date.UTC(2026, 10, 1)),
    new Date(Date.UTC(2026, 10, 2)),
    new Date(Date.UTC(2026, 9, 28)),
    'D401',
    new Date(Date.UTC(2026, 10, 5)),
    new Date(Date.UTC(2026, 10, 6)),
    '2 days',
    '',
    '',
    'L&T',
    'BHEL',
    'Compressor',
  ]);
  r2.getCell(7).numFmt = 'm/d/yy';
  r2.getCell(8).numFmt = 'm/d/yy';

  // Row 3: Blank No. of Days with valid in-month Excel Date cells (Nov 8 -> Nov 10 = 3 inclusive days -> 24 MH)
  const r3 = wsDates.addRow([
    'Refinery Project',
    3,
    '',
    '',
    '',
    'D402',
    new Date(Date.UTC(2026, 10, 8)),
    new Date(Date.UTC(2026, 10, 10)),
    '',
    '',
    '',
    'Toyo',
    'Sulzer',
    'Pump',
  ]);
  r3.getCell(7).numFmt = 'm/d/yy';
  r3.getCell(8).numFmt = 'm/d/yy';

  // Row 4: Non-date placeholder "Pending" in Inspection Attended From + annotated QAP Approval Date ("Approved 14-Nov-26")
  wsDates.addRow([
    'Refinery Project',
    2,
    '',
    '',
    '',
    'D403',
    'Pending',
    '-',
    '1.5 days',
    'Approved 14-Nov-26',
    '',
    'Saipem',
    'Micon',
    'Valves',
  ]);

  // Row 5: Non-date placeholder "Cancelled" in Inspection Attended From + valid Review dates in Nov 2026
  wsDates.addRow([
    'Refinery Project',
    1,
    '',
    '',
    '',
    'D404',
    'Cancelled',
    '',
    '0.5 day',
    'NA',
    '18-Nov-26',
    'Petrofac',
    'Rotork',
    'Actuator',
  ]);

  // Row 6: Unparseable/missing days without inspection dates -> 0 MH, but MUST remain visible in sourceCallsExcel2
  wsDates.addRow([
    'Refinery Project',
    0,
    '',
    '',
    '',
    'D405',
    '',
    '',
    'TBD',
    '20-Nov-26',
    '',
    'Fluor',
    'Siemens',
    'Motor',
  ]);

  const bufDates = Buffer.from(await wbDates.xlsx.writeBuffer());
  const parsedDates = ExcelService.parseWorkbookBuffer(bufDates, 'real_calls.xlsx', 'excel2');
  const mapDates = ExcelService.generateDefaultMapping('excel2', parsedDates.sheets[0]);

  const getMapped = (cf: string) => mapDates.fields.find((f) => f.canonicalField === cf)?.mappedHeader;
  assertEqual(getMapped('job_number'), 'Job No', 'Auto-Map: Prefers "Job No" over earlier "Job Name"');
  assertEqual(getMapped('inspection_from'), 'Inspection Attended (From)', 'Auto-Map: Prefers "Inspection Attended (From)" over earlier "Scheduled From Date"');
  assertEqual(getMapped('inspection_upto'), 'Inspection Attended (Upto)', 'Auto-Map: Prefers "Inspection Attended (Upto)" over earlier "Scheduled To Date"');
  assertEqual(getMapped('number_of_days'), 'Total No. of Days', 'Auto-Map: Prefers "Total No. of Days" over earlier "Call Notice Days"');
  assertEqual(getMapped('qap_approval'), 'QAP Approval Date', 'Auto-Map: Prefers "QAP Approval Date" over earlier "QAP rev. request"');
  assertEqual(getMapped('review_dates'), 'Review dates', 'Auto-Map: Maps "Review dates" cleanly');

  const extracted = ExcelService.extractSheetRows(bufDates, 'CallLogs');
  const emptyM1: any = { workbookType: 'excel1', selectedSheet: '', fields: [], isValid: true, validationErrors: [], validationWarnings: [] };
  const emptyM3: any = { workbookType: 'excel3', selectedSheet: '', fields: [], isValid: true, validationErrors: [], validationWarnings: [] };

  // Verify D401: US-formatted Excel date 2026-11-05..06 + "2 days" -> 16 MH (NOT flipped to May!)
  const calc401 = ExcelService.analyzeJob('D401', '2026-11', [], emptyM1, extracted.rows, mapDates, [], emptyM3, 0);
  assertEqual(calc401.inspection, 16, 'Excel Date Serial (m/d/yy) + "2 days": D401 Inspection = 16 MH in 2026-11');
  assertEqual(calc401.sourceCallsExcel2?.[0]?.inspectionFrom, '2026-11-05', 'Excel Date Serial: Stored unambiguously as 2026-11-05');

  // Verify D402: Blank No. of Days on in-month Nov 8 -> Nov 10 -> derives 3 days -> 24 MH
  const calc402 = ExcelService.analyzeJob('D402', '2026-11', [], emptyM1, extracted.rows, mapDates, [], emptyM3, 0);
  assertEqual(calc402.inspection, 24, 'Blank No. of Days derivation: D402 (Nov 8-10) = 3 derived days × 8 = 24 MH');

  // Verify D403: "Pending" in Inspection From does NOT block annotated QAP date "Approved 14-Nov-26"
  const calc403 = ExcelService.analyzeJob('D403', '2026-11', [], emptyM1, extracted.rows, mapDates, [], emptyM3, 0);
  assertEqual(calc403.others, 1.5, 'Non-date placeholder safety: D403 QAP "Approved 14-Nov-26" with "1.5 days" = 1.5 MH Others');
  assertEqual(calc403.inspection, 0, 'Non-date placeholder safety: D403 Inspection = 0 MH');

  // Verify D404: "Cancelled" in Inspection From does NOT block Review dates "18-Nov-26"
  const calc404 = ExcelService.analyzeJob('D404', '2026-11', [], emptyM1, extracted.rows, mapDates, [], emptyM3, 0);
  assertEqual(calc404.others, 0.5, 'Non-date placeholder safety: D404 Review "18-Nov-26" with "0.5 day" = 0.5 MH Others');

  // Verify D405: Invalid/missing days row is preserved in sourceCallsExcel2 for audit visibility
  const calc405 = ExcelService.analyzeJob('D405', '2026-11', [], emptyM1, extracted.rows, mapDates, [], emptyM3, 0);
  assertEqual(calc405.sourceCallsExcel2?.length, 1, 'Row visibility: D405 with non-numeric Days ("TBD") is preserved in sourceCallsExcel2');
  assertEqual(calc405.total, 0, 'Row visibility: D405 contributes 0 MH');

  // 7b. Month-mismatch detection: Evaluate Nov 2026 calls against wrong month (2026-12) -> suggests 2026-11
  const reconWrongMonth = ExcelService.reconcileJobs(null, null, bufDates, mapDates, null, null, '2026-12');
  assertEqual(reconWrongMonth.suggestedEvaluationMonth, '2026-11', 'Month Diagnostics: Suggests 2026-11 when Excel 2 calls are in Nov 2026 and active month is Dec 2026');
  assert((reconWrongMonth.detectedExcel2Months?.['2026-11'] || 0) >= 4, 'Month Diagnostics: Detects 4+ call rows in 2026-11');

  const reconRightMonth = ExcelService.reconcileJobs(null, null, bufDates, mapDates, null, null, '2026-11');
  assertEqual(reconRightMonth.suggestedEvaluationMonth, null, 'Month Diagnostics: No mismatch warning when active month matches Excel 2 calls');

  // 7c. Duplicate column headers are cleanly deduplicated without overwriting
  const wbDup = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    wbDup,
    XLSX.utils.aoa_to_sheet([
      ['Job No', 'From', 'Upto', 'From', 'Upto', 'No. of Days'],
      ['D501', '2026-09-01', '2026-09-02', '2026-11-03', '2026-11-04', 2],
    ]),
    'DupHeaders'
  );
  const bufDup = XLSX.write(wbDup, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  const dupData = ExcelService.extractSheetRows(bufDup, 'DupHeaders');
  assert(dupData.headers.includes('From') && dupData.headers.includes('From (2)'), 'Duplicate Headers: Distinct columns "From" and "From (2)" preserved');
  assertEqual(dupData.rows[0]?.['From'], '2026-09-01', 'Duplicate Headers: First "From" column value preserved');
  assertEqual(dupData.rows[0]?.['From (2)'], '2026-11-03', 'Duplicate Headers: Second "From (2)" column value preserved');

  // Clean up
  ProjectStorage.resetAllWorkbooks();
}

async function testFormulaAuditHardening() {
  console.log('\n[8] Formula Audit Hardening & Short-Form *Others/ Remarks Verification:');

  const emptyM1: any = {
    workbookType: 'excel1',
    selectedSheet: 'Sheet1',
    fields: [
      { canonicalField: 'job_number', mappedHeader: 'Job No', required: true },
      { canonicalField: 'balance_qty', mappedHeader: 'Balance Quantity', required: true },
      { canonicalField: 'ocs_date', mappedHeader: 'OCS Date', required: true },
      { canonicalField: 'head_rpo_to_job_monitor', mappedHeader: 'Head RPO to Job Monitor', required: false },
    ],
    isValid: true,
    validationErrors: [],
    validationWarnings: [],
  };
  const emptyM2: any = {
    workbookType: 'excel2',
    selectedSheet: 'Calls',
    fields: [
      { canonicalField: 'job_number', mappedHeader: 'Job No', required: true },
      { canonicalField: 'contractor', mappedHeader: 'Contractor', required: false },
      { canonicalField: 'supplier', mappedHeader: 'Vendor', required: false },
      { canonicalField: 'item', mappedHeader: 'Item', required: false },
      { canonicalField: 'inspection_from', mappedHeader: 'Inspection From', required: false },
      { canonicalField: 'inspection_upto', mappedHeader: 'Inspection To', required: false },
      { canonicalField: 'qap_approval', mappedHeader: 'QAP appl.', required: false },
      { canonicalField: 'review_dates', mappedHeader: 'Review dates', required: false },
      { canonicalField: 'number_of_days', mappedHeader: 'No. of Days', required: false },
    ],
    isValid: true,
    validationErrors: [],
    validationWarnings: [],
  };
  const emptyM3: any = {
    workbookType: 'excel3',
    selectedSheet: 'Summary',
    fields: [
      { canonicalField: 'job_number', mappedHeader: 'Job No', required: true },
      { canonicalField: 'meeting', mappedHeader: 'Meeting', required: false },
      { canonicalField: 'remarks', mappedHeader: 'Remarks', required: false },
    ],
    isValid: true,
    validationErrors: [],
    validationWarnings: [],
  };

  // 8a. Excel 1: Placeholder Head RPO ('-', 'N/A') -> FD f/up; annotated OCS Date ('OCS 14-Nov-26') -> OCS Done
  const rows1 = [
    { 'Job No': 'A101', 'Balance Quantity': 0, 'OCS Date': '-', 'Head RPO to Job Monitor': '-' },
    { 'Job No': 'A101', 'Balance Quantity': 0, 'OCS Date': 'N/A', 'Head RPO to Job Monitor': 'N/A' },
    { 'Job No': 'A101', 'Balance Quantity': 2, 'OCS Date': '', 'Head RPO to Job Monitor': '' },
    { 'Job No': 'A102', 'Balance Quantity': 0, 'OCS Date': 'OCS 14-Nov-26', 'Head RPO to Job Monitor': '' },
    { 'Job No': 'A102', 'Balance Quantity': 0, 'OCS Date': '2026-11-20', 'Head RPO to Job Monitor': '' },
  ];

  const calcA101 = ExcelService.analyzeJob('A101', '2026-11', rows1, emptyM1, [], emptyM2, [], emptyM3, 0);
  assertEqual(calcA101.runningOrders, 1, 'Audit Fix 1: A101 Running Orders = 1');
  assertEqual(calcA101.fd, 2, 'Audit Fix 1: Placeholder Head RPO ("-", "N/A") treated as blank -> FD = 2');
  assertEqual(calcA101.ocsDone, 0, 'Audit Fix 1: Placeholder OCS Date ("-", "N/A") -> OCS Done = 0');
  assertEqual(calcA101.expediting, 2, 'Audit Fix 1: A101 Expediting = 2 × (1 + 0) = 2 MH');

  const calcA102 = ExcelService.analyzeJob('A102', '2026-11', rows1, emptyM1, [], emptyM2, [], emptyM3, 0);
  assertEqual(calcA102.ocsDone, 2, 'Audit Fix 2: Annotated "OCS 14-Nov-26" and "2026-11-20" both counted in 2026-11 -> OCS = 2');
  assertEqual(calcA102.expediting, 4, 'Audit Fix 2: A102 Expediting = 2 × (0 + 2) = 4 MH');

  // 8b. Excel 2: Explicit out-of-month QAP date must NOT fall through to Call Date in target month
  const rows2 = [
    {
      'Job No': 'A201',
      Contractor: 'EPC One',
      Vendor: 'Supplier One',
      Item: 'Valve',
      'Inspection From': '',
      'Inspection To': '',
      'QAP appl.': '15-Oct-26', // Explicit out-of-month date
      'QAP Approval Date': '',
      'Review dates': '',
      'Call Date': '02-Nov-26', // In-month Call Date must NOT override explicit Oct QAP date
      'No. of Days': 1,
    },
    {
      'Job No': 'A202',
      Contractor: 'EPC Two',
      Vendor: 'Supplier Two',
      Item: 'Pump',
      'Inspection From': '',
      'Inspection To': '',
      'QAP appl.': 'Yes', // Non-date indicator -> allowed to check QAP Approval Date
      'QAP Approval Date': '10-Nov-26',
      'Review dates': '',
      'Call Date': '02-Nov-26',
      'No. of Days': 1,
    },
  ];

  const calcA201 = ExcelService.analyzeJob('A201', '2026-11', [], emptyM1, rows2, emptyM2, [], emptyM3, 0);
  assertEqual(calcA201.others, 0, 'Audit Fix 3: Explicit Oct QAP date does NOT fall through to Nov Call Date (Others = 0)');

  const calcA202 = ExcelService.analyzeJob('A202', '2026-11', [], emptyM1, rows2, emptyM2, [], emptyM3, 0);
  assertEqual(calcA202.others, 1, 'Audit Fix 3: Non-date QAP "Yes" with Nov QAP Approval Date is included (Others = 1)');

  // 8c. Excel Output Assigned WH, Shortfall formula, and *Others/ Remarks (Col 13)
  const calcZero = ExcelService.analyzeJob('A999', '2026-11', [], emptyM1, [], emptyM2, [], emptyM3, 0);
  const reviewsMap: Record<string, any> = {
    A101: { ...calcA101, assignedWh: 10, approvalStatus: 'APPROVED' },
    A102: { ...calcA102, assignedWh: null, approvalStatus: 'APPROVED' },
    A999: { ...calcZero, assignedWh: null, approvalStatus: 'APPROVED' },
  };

  const outRes = await ExcelService.generateOutputWorkbook(null, null, reviewsMap, '2026-11');
  const wbVerify = new ExcelJS.Workbook();
  await wbVerify.xlsx.load(Buffer.from(outRes.buffer) as any);
  const ws = wbVerify.worksheets[0];

  assertEqual(ws.getRow(4).getCell(11).value, 10, 'Excel Export: A101 Assigned WH = 10 in Col 11');
  assertEqual((ws.getRow(4).getCell(12).value as any)?.formula, 'IF(ISNUMBER(K4),K4-J4,"")', 'Excel Export: A101 Shortfall formula in Col 12');
  assertEqual((ws.getRow(4).getCell(12).value as any)?.result, 8, 'Excel Export: A101 Shortfall cached result = 10 - 2 = 8');
  assertEqual(
    String(ws.getRow(4).getCell(13).value ?? ''),
    'RO: 1 | FD: 2 | Exp: 2 MH | Total: 2 MH | Assigned WH: 10 | Shortfall: 8',
    'Remarks Summary: A101 outputs exact non-zero RO, FD, Exp, Total, Assigned WH & Shortfall'
  );
  assertEqual(ws.getRow(5).getCell(11).value, null, 'Excel Export: A102 unassigned Assigned WH is blank');
  assertEqual((ws.getRow(5).getCell(12).value as any)?.result ?? '', '', 'Excel Export: A102 unassigned Shortfall is blank');
  assertEqual(
    String(ws.getRow(5).getCell(13).value ?? ''),
    'OCS: 2 (2026-11-14, 2026-11-20) | Exp: 4 MH | Total: 4 MH',
    'Remarks Summary: A102 includes eligible OCS dates in normalized short form'
  );
  assertEqual(
    String(ws.getRow(6).getCell(13).value ?? ''),
    '',
    'Remarks Summary: All-zero job A999 leaves *Others/ Remarks completely blank'
  );
}

testExcel3Generation()
  .then(() => testStorageLifecycle())
  .then(() => testTimezoneAndStrictSelection())
  .then(() => testOptionalExcel3AndFullExcel2Discovery())
  .then(() => testExcel2DataFetchingAccuracy())
  .then(() => testFormulaAuditHardening())
  .then(() => {
    console.log(`\n======================================================`);
    console.log(`Test Execution Finished: ${passed} passed, ${failed} failed.`);
    console.log(`======================================================\n`);
    if (failed > 0) {
      process.exit(1);
    } else {
      process.exit(0);
    }
  })
  .catch((err) => {
    console.error('Unhandled failure:', err);
    process.exit(1);
  });
