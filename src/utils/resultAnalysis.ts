import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import type { DatasetMetadata } from '../types/text2sql';

export type GradeOutcome = 'pass' | 'fail' | 'ne' | 'absent';

export interface GradeInterpretation {
  symbol: string;
  label: string;
  meaning: string;
  scalePoints10: number | null;
  outcome: GradeOutcome;
}

export interface SubjectDefinition {
  code: string;
  name: string;
  shortName: string;
  credits: number;
  gradeCol: string;
  gpCol?: string;
  isCore: boolean;
}

export interface StudentSubjectCell {
  code: string;
  subjectName: string;
  credits: number;
  rawGrade: string | null;
  gradePoints: number | null;
  interpretation: GradeInterpretation;
}

export interface AnalyzedStudentRow {
  slNo: number;
  usn: string;
  name: string;
  batchType: 'Regular' | 'Lateral (-T)' | 'Backlog';
  subjects: Record<string, StudentSubjectCell>;
  creditsRequired: number;
  creditsEarned: number;
  creditAttainmentPct: number | null;
  sgpa: number | null;
  cgpa: number | null;
  passedCount: number;
  failedCount: number;
  neCount: number;
  absentCount: number;
  appearedCount: number;
  overallStatus: 'All Clear' | 'Has Backlogs (F)' | 'Not Eligible (NE)' | 'Audit Only';
  overallStanding: string;
}

export interface SubjectAnalysisSummary {
  code: string;
  name: string;
  shortName: string;
  credits: number;
  isCore: boolean;
  totalStudents: number;
  registeredCount: number;
  appearedCount: number;
  passedCount: number;
  failedCount: number;
  neCount: number;
  absentCount: number;
  passPctOfRegistered: number;
  passPctOfAppeared: number;
  avgGradePoints: number | null;
  gradeCounts: Record<string, number>;
}

export interface DistributionBucket {
  label: string;
  count: number;
  pct: number;
}

export interface DatasetResultAnalysis {
  datasetId: string;
  datasetName: string;
  isSupported: boolean;
  unsupportedReason?: string;
  subjects: SubjectDefinition[];
  students: AnalyzedStudentRow[];
  subjectSummaries: SubjectAnalysisSummary[];
  creditBuckets: DistributionBucket[];
  requiredCreditBuckets: DistributionBucket[];
  sgpaBands: DistributionBucket[];
  activeGradeOrder: string[];
  overallCoreGradeCounts: Record<string, number>;
  overallCoreGradeTotal: number;
  overview: {
    totalStudents: number;
    regularCount: number;
    lateralCount: number;
    backlogCount: number;
    standardSemCredits: number;
    avgCreditsRequired: number;
    avgCreditsEarned: number;
    creditAttainmentPct: number;
    studentsRegisteredFullSem: number;
    studentsWithFullCredits: number;
    studentsWithFullCreditsPct: number;
    studentsWithMaxSemCredits: number;
    maxCreditsPerStudent: number;
    studentsWithZeroCredits: number;
    allClearCount: number;
    allClearPct: number;
    studentsWithFCount: number;
    studentsWithNeCount: number;
    avgSgpa: number;
    avgCgpa: number;
    highestSgpa: number;
    highestCgpa: number;
  };
}

export const GRADING_SYSTEM_LEGEND: Array<{
  symbol: string;
  meaning: string;
  points: string;
  outcome: GradeOutcome;
}> = [
  { symbol: 'S / O', meaning: 'Outstanding', points: '10', outcome: 'pass' },
  { symbol: 'A+ / A', meaning: 'Excellent', points: '9', outcome: 'pass' },
  { symbol: 'B+ / B', meaning: 'Very Good', points: '8', outcome: 'pass' },
  { symbol: 'C+ / C', meaning: 'Good', points: '7 (6 Old)', outcome: 'pass' },
  { symbol: 'D', meaning: 'Average', points: '6', outcome: 'pass' },
  { symbol: 'E', meaning: 'Pass', points: '4', outcome: 'pass' },
  { symbol: 'Pass', meaning: 'Cleared (Audit Course)', points: '0 Cr', outcome: 'pass' },
  { symbol: 'F', meaning: 'Fail', points: '0', outcome: 'fail' },
  { symbol: 'NE', meaning: 'Not Eligible', points: '—', outcome: 'ne' },
  { symbol: 'Empty', meaning: 'Not Appeared / Absent', points: '—', outcome: 'absent' },
];

export const MSRIT_SEM3_SUBJECTS: SubjectDefinition[] = [
  {
    code: 'CS32',
    name: 'Data Structures',
    shortName: 'Data Structures',
    credits: 4,
    gradeCol: 'cs32_data_structures_grade',
    gpCol: 'cs32_data_structures_gp',
    isCore: true,
  },
  {
    code: 'CS33',
    name: 'Discrete Mathematical Structures',
    shortName: 'Discrete Math',
    credits: 4,
    gradeCol: 'cs33_dms_grade',
    gpCol: 'cs33_dms_gp',
    isCore: true,
  },
  {
    code: 'CS31',
    name: 'Engineering Mathematics-III',
    shortName: 'Engg. Math-III',
    credits: 4,
    gradeCol: 'cs31_math3_grade',
    gpCol: 'cs31_math3_gp',
    isCore: true,
  },
  {
    code: 'CS34',
    name: 'Theory of Computation',
    shortName: 'Theory of Comp.',
    credits: 4,
    gradeCol: 'cs34_toc_grade',
    gpCol: 'cs34_toc_gp',
    isCore: true,
  },
  {
    code: 'CS35',
    name: 'Analog and Digital Design',
    shortName: 'Analog & Digital',
    credits: 4,
    gradeCol: 'cs35_add_grade',
    gpCol: 'cs35_add_gp',
    isCore: true,
  },
  {
    code: 'CS36',
    name: 'Object Oriented Programming',
    shortName: 'OOP',
    credits: 3,
    gradeCol: 'cs36_oop_grade',
    gpCol: 'cs36_oop_gp',
    isCore: true,
  },
  {
    code: 'CSL37',
    name: 'Object Oriented Programming Lab',
    shortName: 'OOP Lab',
    credits: 1,
    gradeCol: 'csl37_oop_lab_grade',
    gpCol: 'csl37_oop_lab_gp',
    isCore: true,
  },
  {
    code: 'CSL38',
    name: 'Data Structures Lab',
    shortName: 'DS Lab',
    credits: 1,
    gradeCol: 'csl38_ds_lab_grade',
    gpCol: 'csl38_ds_lab_gp',
    isCore: true,
  },
  {
    code: 'AM31',
    name: 'Additional Mathematics-I',
    shortName: 'Addl. Math-I',
    credits: 0,
    gradeCol: 'am31_add_math1_grade',
    isCore: false,
  },
  {
    code: 'MATDIP401',
    name: 'Advanced Mathematics-II',
    shortName: 'Adv. Math-II',
    credits: 0,
    gradeCol: 'matdip401_adv_math2_grade',
    isCore: false,
  },
  {
    code: 'CS33(O)',
    name: 'Discrete Math Structures (Old)',
    shortName: 'DMS (Old)',
    credits: 4,
    gradeCol: 'cs33_old_dms_grade',
    gpCol: 'cs33_old_dms_gp',
    isCore: false,
  },
  {
    code: 'CS31(O)',
    name: 'Engg. Mathematics-III (Old)',
    shortName: 'Math-III (Old)',
    credits: 4,
    gradeCol: 'cs31_old_math3_grade',
    isCore: false,
  },
];

const KNOWN_GRADE_TOKENS = new Set([
  'O', 'S', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'E', 'F', 'NE',
  'PASS', 'P', 'FAIL', 'AB', 'ABS', 'ABSENT',
]);

const NON_SUBJECT_COLUMN_REGEX =
  /^(sl_no|sno|sr_no|serial_no|slno|usn|student_id|roll_no|reg_no|register_no|registration_no|hall_ticket|name|full_name|student_name|candidate_name|batch|section|sem|semester|branch|dept|department|gender|scholarship_status|result|overall_result|status|overall_status|remarks|ack_no|sgpa|cgpa|gpa|tgp_prev|tcre_prev|cuml_points|cuml_credits|cuml_reg_credits|credits_acquired|credits_registered|credits_earned|credits_required|crdt_acq_in_crnt_sem|crdt_regd_in_crnt_sem)$/i;

export function interpretGradeSymbol(raw: string | number | null | undefined): GradeInterpretation {
  if (raw === null || raw === undefined) {
    return {
      symbol: 'ABS',
      label: 'Absent',
      meaning: 'Not Appeared / Absent',
      scalePoints10: null,
      outcome: 'absent',
    };
  }
  const str = String(raw).trim();
  if (!str) {
    return {
      symbol: 'ABS',
      label: 'Absent',
      meaning: 'Not Appeared / Absent',
      scalePoints10: null,
      outcome: 'absent',
    };
  }

  const upper = str.toUpperCase();
  switch (upper) {
    case 'O':
      return { symbol: 'O', label: 'O', meaning: 'Outstanding', scalePoints10: 10, outcome: 'pass' };
    case 'S':
      return { symbol: 'S', label: 'S', meaning: 'Outstanding (S)', scalePoints10: 10, outcome: 'pass' };
    case 'A+':
      return { symbol: 'A+', label: 'A+', meaning: 'Excellent (A+)', scalePoints10: 9, outcome: 'pass' };
    case 'A':
      return { symbol: 'A', label: 'A', meaning: 'Excellent (A)', scalePoints10: 9, outcome: 'pass' };
    case 'B+':
      return { symbol: 'B+', label: 'B+', meaning: 'Very Good (B+)', scalePoints10: 8, outcome: 'pass' };
    case 'B':
      return { symbol: 'B', label: 'B', meaning: 'Very Good (B)', scalePoints10: 8, outcome: 'pass' };
    case 'C+':
      return { symbol: 'C+', label: 'C+', meaning: 'Good (C+)', scalePoints10: 7, outcome: 'pass' };
    case 'C':
      return { symbol: 'C', label: 'C', meaning: 'Good (C)', scalePoints10: 7, outcome: 'pass' };
    case 'D':
      return { symbol: 'D', label: 'D', meaning: 'Average (D)', scalePoints10: 6, outcome: 'pass' };
    case 'E':
      return { symbol: 'E', label: 'E', meaning: 'Pass (E)', scalePoints10: 4, outcome: 'pass' };
    case 'PASS':
    case 'P':
      return { symbol: 'Pass', label: 'Pass', meaning: 'Cleared (Audit)', scalePoints10: null, outcome: 'pass' };
    case 'F':
    case 'FAIL':
      return { symbol: 'F', label: 'F', meaning: 'Fail', scalePoints10: 0, outcome: 'fail' };
    case 'NE':
      return { symbol: 'NE', label: 'NE', meaning: 'Not Eligible', scalePoints10: null, outcome: 'ne' };
    case 'AB':
    case 'ABS':
    case 'ABSENT':
      return {
        symbol: 'ABS',
        label: 'Absent',
        meaning: 'Not Appeared / Absent',
        scalePoints10: null,
        outcome: 'absent',
      };
    default:
      return { symbol: str, label: str, meaning: str, scalePoints10: null, outcome: 'pass' };
  }
}

export function isResultAnalysisDataset(dataset: DatasetMetadata | null | undefined): boolean {
  if (!dataset) return false;
  if (dataset.id === 'msrit_cse_sem3_results_2022') return true;
  const cols = dataset.columns;
  if (cols.some((c) => c.name === 'cs32_data_structures_grade')) return true;

  const hasAcademicMetric = cols.some((c) =>
    /^(sgpa|cgpa|credits_acquired|credits_registered|crdt_acq|crdt_regd)/i.test(c.name)
  );
  const gradeLikeColumns = cols.filter((c) => {
    if (c.type !== 'TEXT' || NON_SUBJECT_COLUMN_REGEX.test(c.name)) return false;
    if (/_(grade|gr)$/i.test(c.name)) return true;
    const topVals = c.topValues.map((tv) => String(tv.value).trim().toUpperCase());
    if (topVals.length > 0 && topVals.every((v) => KNOWN_GRADE_TOKENS.has(v))) return true;
    return false;
  });

  return gradeLikeColumns.length >= 2 || (hasAcademicMetric && gradeLikeColumns.length >= 1);
}

function toTitleCase(text: string): string {
  return text
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => (w.length <= 3 && /^[a-z0-9]+$/i.test(w) ? w.toUpperCase() : w[0].toUpperCase() + w.slice(1)))
    .join(' ');
}

function parseSubjectCodeAndName(colName: string, originalName: string): { code: string; name: string; shortName: string } {
  const cleanOrig = originalName
    .replace(/[_\s]+(grade|gr)$/i, '')
    .replace(/\(\s*\d+\s*cr(edits?)?\s*\)/gi, '')
    .trim();
  const base = colName.replace(/_(grade|gr)$/i, '');

  // Match course code prefix like CS42, CSL47, 21CS42, MATDIP401, AM31, IS51, EC32
  const codeMatch = base.match(/^((?:\d{2})?[a-z]{2,6}\d{2,4}[a-z]?)(?:_(.+))?$/i);
  if (codeMatch) {
    const code = codeMatch[1].toUpperCase();
    const rest = codeMatch[2] ? toTitleCase(codeMatch[2].replace(/_/g, ' ')) : code;
    const fullName = cleanOrig.length > code.length + 1 ? toTitleCase(cleanOrig.replace(/_/g, ' ')) : rest;
    const shortName = rest.length > 18 ? rest.slice(0, 17).trim() + '…' : rest;
    return { code, name: fullName, shortName };
  }

  const fallbackLabel = toTitleCase((cleanOrig || base).replace(/_/g, ' '));
  const shortCode = base.toUpperCase().slice(0, 10);
  return {
    code: shortCode,
    name: fallbackLabel,
    shortName: fallbackLabel.length > 18 ? fallbackLabel.slice(0, 17).trim() + '…' : fallbackLabel,
  };
}

function inferSubjectCreditsFromRows(
  rows: Array<Record<string, string | number | null>>,
  gradeCol: string,
  gpCol: string | undefined,
  code: string,
  originalName: string,
  nonNullCount: number
): { credits: number; isCore: boolean } {
  // 1. Explicit credit number inside original header like "CS42 (4)" or "CS42 [3 Cr]"
  const headerCrMatch = originalName.match(/(?:\(|\[)\s*(\d)\s*(?:cr(?:edits?)?)?\s*(?:\)|\])/i);
  if (headerCrMatch) {
    const cr = Number(headerCrMatch[1]);
    return { credits: cr, isCore: cr > 0 };
  }

  // 2. Infer from GP / Grade points scale across rows (e.g. S=10, gp=40 -> 4 Cr)
  if (gpCol) {
    const creditFreq = new Map<number, number>();
    for (const row of rows) {
      const g = row[gradeCol];
      const gp = toNum(row[gpCol]);
      if (g === null || g === undefined || gp === null || gp <= 0) continue;
      const interp = interpretGradeSymbol(g);
      if (interp.scalePoints10 && interp.scalePoints10 > 0) {
        const ratio = gp / interp.scalePoints10;
        const rounded = Math.round(ratio);
        if (rounded >= 1 && rounded <= 6 && Math.abs(ratio - rounded) <= 0.25) {
          creditFreq.set(rounded, (creditFreq.get(rounded) ?? 0) + 1);
        }
      }
    }
    if (creditFreq.size > 0) {
      const bestCredit = Array.from(creditFreq.entries()).sort((a, b) => b[1] - a[1])[0][0];
      const sparseRatio = rows.length > 0 ? nonNullCount / rows.length : 1;
      return { credits: bestCredit, isCore: sparseRatio >= 0.25 };
    }
  }

  // 3. Check if Pass-only / Audit course (MATDIP, AM31, DIP, AUDIT)
  let passOnlyCount = 0;
  let letterGradeCount = 0;
  for (const row of rows) {
    const g = row[gradeCol];
    if (g === null || g === undefined || String(g).trim() === '') continue;
    const upper = String(g).trim().toUpperCase();
    if (upper === 'PASS' || upper === 'P') passOnlyCount++;
    else if (KNOWN_GRADE_TOKENS.has(upper)) letterGradeCount++;
  }
  if (/^(MATDIP|AM\d+|DIP|AUDIT|NCMC)/i.test(code) || (passOnlyCount > 0 && letterGradeCount === 0)) {
    return { credits: 0, isCore: false };
  }

  // 4. Lab vs Theory heuristic default
  const sparseRatio = rows.length > 0 ? nonNullCount / rows.length : 1;
  if (/L\d+$/i.test(code) || /lab/i.test(originalName)) {
    return { credits: 1, isCore: sparseRatio >= 0.25 };
  }
  return { credits: 4, isCore: sparseRatio >= 0.25 };
}

function detectSubjectsFromDataset(
  dataset: DatasetMetadata,
  rows: Array<Record<string, string | number | null>>
): SubjectDefinition[] {
  const colNames = new Set(dataset.columns.map((c) => c.name));
  if (dataset.id === 'msrit_cse_sem3_results_2022' || colNames.has('cs32_data_structures_grade')) {
    return MSRIT_SEM3_SUBJECTS.filter((s) => colNames.has(s.gradeCol));
  }

  const detected: SubjectDefinition[] = [];
  const usedCodes = new Set<string>();

  for (const col of dataset.columns) {
    if (col.type !== 'TEXT' || NON_SUBJECT_COLUMN_REGEX.test(col.name)) continue;
    const lower = col.name.toLowerCase();

    const matchesHeaderPattern =
      /_(grade|gr)$/i.test(lower) ||
      /^(sub|subject|course)_?\d*/i.test(lower) ||
      /^(?:\d{2})?[a-z]{2,6}\d{2,4}(?:_|$)/i.test(lower);

    // Inspect actual cell values to confirm this holds letter grades
    let gradeValueHits = 0;
    let nonNullCount = 0;
    for (const row of rows) {
      const val = row[col.name];
      if (val === null || val === undefined || String(val).trim() === '') continue;
      nonNullCount++;
      if (KNOWN_GRADE_TOKENS.has(String(val).trim().toUpperCase())) {
        gradeValueHits++;
      }
    }

    const gradePurity = nonNullCount > 0 ? gradeValueHits / nonNullCount : 0;
    const isGradeColumn =
      gradeValueHits > 0 && (matchesHeaderPattern ? gradePurity >= 0.5 : gradePurity >= 0.8);
    if (!isGradeColumn) continue;

    const base = lower.replace(/_(grade|gr)$/i, '');
    const parsed = parseSubjectCodeAndName(col.name, col.originalName);
    let code = parsed.code;
    if (usedCodes.has(code)) {
      code = `${code}_${detected.length + 1}`;
    }
    usedCodes.add(code);

    const gpCandidate = dataset.columns.find(
      (c) =>
        (c.type === 'INTEGER' || c.type === 'REAL') &&
        (c.name.toLowerCase() === `${base}_gp` ||
          c.name.toLowerCase() === `${base}_points` ||
          c.name.toLowerCase() === `${code.toLowerCase()}_gp`)
    );

    const { credits, isCore } = inferSubjectCreditsFromRows(
      rows,
      col.name,
      gpCandidate?.name,
      code,
      col.originalName,
      nonNullCount
    );

    detected.push({
      code,
      name: parsed.name,
      shortName: parsed.shortName,
      credits,
      gradeCol: col.name,
      gpCol: gpCandidate?.name,
      isCore,
    });
  }

  return detected;
}

function classifyStanding(
  sgpa: number | null,
  creditsRequired: number,
  creditsEarned: number,
  failedCount: number,
  neCount: number
): string {
  if (creditsRequired === 0) {
    return failedCount === 0 && neCount === 0 ? 'Audit Cleared' : 'Audit Pending';
  }
  if (failedCount > 0 || neCount > 0 || creditsEarned < creditsRequired) {
    return 'With Backlogs / Pending';
  }
  if (sgpa === null) return 'Cleared';
  if (sgpa >= 7.75) return 'Distinction (FCD)';
  if (sgpa >= 6.75) return 'First Class (FC)';
  if (sgpa >= 5.0) return 'Second Class (SC)';
  return 'Pass Class';
}

function toNum(v: string | number | null | undefined): number | null {
  if (v === null || v === undefined || v === '') return null;
  const n = Number(v);
  return Number.isFinite(n) ? n : null;
}

export function analyzeResultDataset(
  dataset: DatasetMetadata,
  rows: Array<Record<string, string | number | null>>
): DatasetResultAnalysis {
  const subjects = detectSubjectsFromDataset(dataset, rows);
  if (subjects.length === 0 || rows.length === 0) {
    return {
      datasetId: dataset.id,
      datasetName: dataset.name,
      isSupported: false,
      unsupportedReason:
        'This dataset does not contain subject-wise grade columns. Select "MSRIT CSE Sem-3 Grade Report (2022)" or upload any student result CSV/Excel sheet with subject grade columns.',
      subjects: [],
      students: [],
      subjectSummaries: [],
      creditBuckets: [],
      requiredCreditBuckets: [],
      sgpaBands: [],
      activeGradeOrder: [],
      overallCoreGradeCounts: {},
      overallCoreGradeTotal: 0,
      overview: {
        totalStudents: rows.length,
        regularCount: 0,
        lateralCount: 0,
        backlogCount: 0,
        standardSemCredits: 0,
        avgCreditsRequired: 0,
        avgCreditsEarned: 0,
        creditAttainmentPct: 0,
        studentsRegisteredFullSem: 0,
        studentsWithFullCredits: 0,
        studentsWithFullCreditsPct: 0,
        studentsWithMaxSemCredits: 0,
        maxCreditsPerStudent: 0,
        studentsWithZeroCredits: 0,
        allClearCount: 0,
        allClearPct: 0,
        studentsWithFCount: 0,
        studentsWithNeCount: 0,
        avgSgpa: 0,
        avgCgpa: 0,
        highestSgpa: 0,
        highestCgpa: 0,
      },
    };
  }

  const colNames = new Set(dataset.columns.map((c) => c.name));
  const idCol =
    ['usn', 'student_id', 'roll_no', 'reg_no', 'register_no', 'registration_no', 'hall_ticket'].find(
      (c) => colNames.has(c)
    ) ?? dataset.columns[0]?.name;
  const nameCol =
    ['name', 'full_name', 'student_name', 'candidate_name'].find((c) => colNames.has(c)) ??
    dataset.columns[1]?.name ??
    idCol;
  const slCol = ['sl_no', 'sno', 'sr_no', 'serial_no', 'slno'].find((c) => colNames.has(c));
  const reqCreditsCol = [
    'credits_registered',
    'crdt_regd_in_crnt_sem',
    'credits_required',
    'required_credits',
    'registered_credits',
    'reg_credits',
  ].find((c) => colNames.has(c));
  const earnedCreditsCol = [
    'credits_acquired',
    'crdt_acq_in_crnt_sem',
    'credits_earned',
    'earned_credits',
    'acquired_credits',
    'credits_attained',
  ].find((c) => colNames.has(c));
  const sgpaCol = ['sgpa', 'sem_gpa', 'semester_gpa', 'gpa'].find((c) => colNames.has(c));
  const cgpaCol = ['cgpa', 'cuml_gpa', 'cumulative_gpa'].find((c) => colNames.has(c));

  const coreSubjects = subjects.filter((s) => s.isCore);
  const allGradeKeysUsed = new Set<string>();

  // Detect regular admission year prefix dynamically for batch classification
  const studentsRawMeta = rows.map((r) => String(r[idCol] ?? '').trim());
  const usnYearCounts = new Map<string, number>();
  for (const idStr of studentsRawMeta) {
    const m = idStr.match(/^\d[A-Z]{2}(\d{2})[A-Z]{2,3}\d+/i);
    if (m && !idStr.toUpperCase().endsWith('-T')) {
      usnYearCounts.set(m[1], (usnYearCounts.get(m[1]) ?? 0) + 1);
    }
  }
  const primaryBatchYear = Array.from(usnYearCounts.entries()).sort((a, b) => b[1] - a[1])[0]?.[0];

  const students: AnalyzedStudentRow[] = rows.map((row, idx) => {
    const slNo = slCol ? (toNum(row[slCol]) ?? idx + 1) : idx + 1;
    const usn = String(row[idCol] ?? `STU-${idx + 1}`).trim();
    const name = String(row[nameCol] ?? `Student ${idx + 1}`).trim();

    let batchType: AnalyzedStudentRow['batchType'] = 'Regular';
    if (usn.toUpperCase().endsWith('-T')) {
      batchType = 'Lateral (-T)';
    } else if (primaryBatchYear) {
      const m = usn.match(/^\d[A-Z]{2}(\d{2})[A-Z]{2,3}\d+/i);
      if (m && Number(m[1]) < Number(primaryBatchYear)) {
        batchType = 'Backlog';
      }
    }

    const subjectCells: Record<string, StudentSubjectCell> = {};
    let passedCount = 0;
    let failedCount = 0;
    let neCount = 0;
    let absentCount = 0;
    let appearedCount = 0;

    for (const subj of subjects) {
      const rawGradeVal = row[subj.gradeCol];
      const rawGrade =
        rawGradeVal === null || rawGradeVal === undefined || String(rawGradeVal).trim() === ''
          ? null
          : String(rawGradeVal).trim();
      const gp = subj.gpCol ? toNum(row[subj.gpCol]) : null;
      const interp = interpretGradeSymbol(rawGrade);
      subjectCells[subj.code] = {
        code: subj.code,
        subjectName: subj.name,
        credits: subj.credits,
        rawGrade,
        gradePoints: gp,
        interpretation: interp,
      };

      if (subj.isCore) {
        allGradeKeysUsed.add(interp.symbol);
        if (interp.outcome === 'pass') {
          passedCount++;
          appearedCount++;
        } else if (interp.outcome === 'fail') {
          failedCount++;
          appearedCount++;
        } else if (interp.outcome === 'ne') {
          neCount++;
        } else {
          absentCount++;
        }
      }
    }

    const creditsRequired =
      (reqCreditsCol ? toNum(row[reqCreditsCol]) : null) ??
      subjects.reduce((sum, s) => sum + (subjectCells[s.code].rawGrade !== null ? s.credits : 0), 0);
    const creditsEarned =
      (earnedCreditsCol ? toNum(row[earnedCreditsCol]) : null) ??
      subjects.reduce(
        (sum, s) => sum + (subjectCells[s.code].interpretation.outcome === 'pass' ? s.credits : 0),
        0
      );

    const creditAttainmentPct =
      creditsRequired > 0 ? Number(((creditsEarned / creditsRequired) * 100).toFixed(1)) : null;

    // Fallback SGPA calculation from subjects if dataset has no explicit SGPA column
    let sgpa = sgpaCol ? toNum(row[sgpaCol]) : null;
    if (sgpa === null && creditsRequired > 0) {
      let weightedSum = 0;
      let hasScalePoints = false;
      for (const s of subjects) {
        if (s.credits <= 0) continue;
        const cell = subjectCells[s.code];
        if (cell.gradePoints !== null) {
          weightedSum += cell.gradePoints;
          hasScalePoints = true;
        } else if (cell.interpretation.scalePoints10 !== null) {
          weightedSum += cell.interpretation.scalePoints10 * s.credits;
          hasScalePoints = true;
        }
      }
      if (hasScalePoints) {
        sgpa = Number((weightedSum / creditsRequired).toFixed(2));
      }
    }
    const cgpa = cgpaCol ? toNum(row[cgpaCol]) : null;

    let overallStatus: AnalyzedStudentRow['overallStatus'] = 'All Clear';
    if (creditsRequired === 0) {
      overallStatus = 'Audit Only';
    } else if (failedCount > 0) {
      overallStatus = 'Has Backlogs (F)';
    } else if (neCount > 0 || creditsEarned < creditsRequired) {
      overallStatus = 'Not Eligible (NE)';
    }

    const overallStanding = classifyStanding(sgpa, creditsRequired, creditsEarned, failedCount, neCount);

    return {
      slNo,
      usn,
      name,
      batchType,
      subjects: subjectCells,
      creditsRequired,
      creditsEarned,
      creditAttainmentPct,
      sgpa,
      cgpa,
      passedCount,
      failedCount,
      neCount,
      absentCount,
      appearedCount,
      overallStatus,
      overallStanding,
    };
  });

  const preferredOrder = ['S', 'O', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'E', 'Pass', 'F', 'NE', 'ABS'];
  const activeGradeOrder = preferredOrder.filter((g) => allGradeKeysUsed.has(g));
  for (const g of allGradeKeysUsed) {
    if (!activeGradeOrder.includes(g)) activeGradeOrder.push(g);
  }

  const overallCoreGradeCounts: Record<string, number> = {};
  for (const g of activeGradeOrder) overallCoreGradeCounts[g] = 0;

  const subjectSummaries: SubjectAnalysisSummary[] = subjects.map((subj) => {
    let passedCount = 0;
    let failedCount = 0;
    let neCount = 0;
    let absentCount = 0;
    let gpSum = 0;
    let gpCount = 0;
    const gradeCounts: Record<string, number> = {};
    for (const g of [...activeGradeOrder, 'Pass']) gradeCounts[g] = 0;

    for (const stu of students) {
      const cell = stu.subjects[subj.code];
      const sym = cell.interpretation.symbol;
      gradeCounts[sym] = (gradeCounts[sym] ?? 0) + 1;
      if (subj.isCore) {
        overallCoreGradeCounts[sym] = (overallCoreGradeCounts[sym] ?? 0) + 1;
      }
      if (cell.interpretation.outcome === 'pass') passedCount++;
      else if (cell.interpretation.outcome === 'fail') failedCount++;
      else if (cell.interpretation.outcome === 'ne') neCount++;
      else absentCount++;

      if (cell.gradePoints !== null) {
        gpSum += cell.gradePoints;
        gpCount++;
      }
    }

    const totalStudents = students.length;
    const registeredCount = totalStudents - absentCount;
    const appearedCount = passedCount + failedCount;
    const passPctOfRegistered =
      registeredCount > 0 ? Number(((passedCount / registeredCount) * 100).toFixed(1)) : 0;
    const passPctOfAppeared =
      appearedCount > 0 ? Number(((passedCount / appearedCount) * 100).toFixed(1)) : 0;
    const avgGradePoints = gpCount > 0 ? Number((gpSum / gpCount).toFixed(2)) : null;

    return {
      code: subj.code,
      name: subj.name,
      shortName: subj.shortName,
      credits: subj.credits,
      isCore: subj.isCore,
      totalStudents,
      registeredCount,
      appearedCount,
      passedCount,
      failedCount,
      neCount,
      absentCount,
      passPctOfRegistered,
      passPctOfAppeared,
      avgGradePoints,
      gradeCounts,
    };
  });

  const totalStudents = students.length;
  const reqFreq = new Map<number, number>();
  for (const stu of students) {
    if (stu.creditsRequired > 0) {
      reqFreq.set(stu.creditsRequired, (reqFreq.get(stu.creditsRequired) ?? 0) + 1);
    }
  }
  const coreCreditSum = coreSubjects.reduce((sum, s) => sum + s.credits, 0);
  const modeRequiredCredits =
    reqFreq.size > 0
      ? Array.from(reqFreq.entries()).sort((a, b) => b[1] - a[1] || b[0] - a[0])[0][0]
      : coreCreditSum;
  const standardSemCredits = coreCreditSum > 0 ? coreCreditSum : modeRequiredCredits;

  const sumCreditsRequired = students.reduce((s, st) => s + st.creditsRequired, 0);
  const sumCreditsAttained = students.reduce((s, st) => s + st.creditsEarned, 0);
  const avgCreditsRequired =
    totalStudents > 0 ? Number((sumCreditsRequired / totalStudents).toFixed(1)) : 0;
  const avgCreditsEarned =
    totalStudents > 0 ? Number((sumCreditsAttained / totalStudents).toFixed(1)) : 0;
  const creditAttainmentPct =
    sumCreditsRequired > 0 ? Number(((sumCreditsAttained / sumCreditsRequired) * 100).toFixed(1)) : 0;

  const maxCreditsPerStudent = Math.max(
    ...students.map((s) => Math.max(s.creditsRequired, s.creditsEarned)),
    standardSemCredits,
    1
  );
  const studentsRegisteredFullSem = students.filter(
    (s) => s.creditsRequired === maxCreditsPerStudent
  ).length;
  const studentsWithFullCredits = students.filter(
    (s) => s.creditsRequired > 0 && s.creditsEarned === s.creditsRequired
  ).length;
  const studentsWithMaxSemCredits = students.filter(
    (s) => s.creditsEarned === maxCreditsPerStudent
  ).length;
  const studentsWithZeroCredits = students.filter((s) => s.creditsEarned === 0).length;

  const allClearCount = students.filter((s) => s.overallStatus === 'All Clear').length;
  const studentsWithFCount = students.filter((s) => s.failedCount > 0).length;
  const studentsWithNeCount = students.filter((s) => s.neCount > 0).length;

  const sgpaValues = students.map((s) => s.sgpa).filter((v): v is number => v !== null);
  const cgpaValues = students.map((s) => s.cgpa).filter((v): v is number => v !== null);
  const avgSgpa =
    sgpaValues.length > 0
      ? Number((sgpaValues.reduce((a, b) => a + b, 0) / sgpaValues.length).toFixed(2))
      : 0;
  const avgCgpa =
    cgpaValues.length > 0
      ? Number((cgpaValues.reduce((a, b) => a + b, 0) / cgpaValues.length).toFixed(2))
      : 0;

  const tierHigh = Math.max(1, Math.round(maxCreditsPerStudent * 0.8));
  const tierMid = Math.max(1, Math.round(maxCreditsPerStudent * 0.5));
  const creditBucketDefs =
    maxCreditsPerStudent <= 4
      ? [
          { label: `${maxCreditsPerStudent} Credits (Full Sem)`, match: (c: number) => c === maxCreditsPerStudent },
          { label: `1 – ${maxCreditsPerStudent - 1} Credits`, match: (c: number) => c >= 1 && c < maxCreditsPerStudent },
          { label: '0 Credits', match: (c: number) => c === 0 },
        ]
      : [
          {
            label: `${maxCreditsPerStudent} Credits (Full Sem)`,
            match: (c: number) => c === maxCreditsPerStudent,
          },
          {
            label: `${tierHigh} – ${maxCreditsPerStudent - 1} Credits`,
            match: (c: number) => c >= tierHigh && c < maxCreditsPerStudent,
          },
          {
            label: `${tierMid} – ${tierHigh - 1} Credits`,
            match: (c: number) => c >= tierMid && c < tierHigh,
          },
          {
            label: `1 – ${tierMid - 1} Credits`,
            match: (c: number) => c >= 1 && c < tierMid,
          },
          {
            label: '0 Credits',
            match: (c: number) => c === 0,
          },
        ];

  const creditBuckets: DistributionBucket[] = creditBucketDefs.map((b) => {
    const count = students.filter((s) => b.match(s.creditsEarned)).length;
    return {
      label: b.label,
      count,
      pct: totalStudents > 0 ? Number(((count / totalStudents) * 100).toFixed(1)) : 0,
    };
  });

  const requiredMap = new Map<number, number>();
  for (const stu of students) {
    requiredMap.set(stu.creditsRequired, (requiredMap.get(stu.creditsRequired) ?? 0) + 1);
  }
  const requiredCreditBuckets: DistributionBucket[] = Array.from(requiredMap.entries())
    .sort((a, b) => b[0] - a[0])
    .map(([cr, count]) => ({
      label:
        cr === maxCreditsPerStudent
          ? `${cr} Credits (Full Semester)`
          : cr === 0
          ? '0 Credits (Audit Only)'
          : `${cr} Credits (Backlog / Partial)`,
      count,
      pct: totalStudents > 0 ? Number(((count / totalStudents) * 100).toFixed(1)) : 0,
    }));

  const sgpaBandDefs = [
    { label: '9.00 – 10.00 (Distinction)', match: (v: number) => v >= 9.0 },
    { label: '8.00 – 8.99 (First Class+)', match: (v: number) => v >= 8.0 && v < 9.0 },
    { label: '7.00 – 7.99 (First Class)', match: (v: number) => v >= 7.0 && v < 8.0 },
    { label: '6.00 – 6.99 (Second Class)', match: (v: number) => v >= 6.0 && v < 7.0 },
    { label: '0.01 – 5.99 (Partial Clear)', match: (v: number) => v > 0 && v < 6.0 },
    { label: '0.00 (No Credits)', match: (v: number) => v === 0 },
  ];
  const sgpaBands: DistributionBucket[] = sgpaBandDefs.map((b) => {
    const count = sgpaValues.filter((v) => b.match(v)).length;
    return {
      label: b.label,
      count,
      pct: sgpaValues.length > 0 ? Number(((count / sgpaValues.length) * 100).toFixed(1)) : 0,
    };
  });

  const overallCoreGradeTotal = Object.values(overallCoreGradeCounts).reduce((a, b) => a + b, 0);

  return {
    datasetId: dataset.id,
    datasetName: dataset.name,
    isSupported: true,
    subjects,
    students,
    subjectSummaries,
    creditBuckets,
    requiredCreditBuckets,
    sgpaBands,
    activeGradeOrder,
    overallCoreGradeCounts,
    overallCoreGradeTotal,
    overview: {
      totalStudents,
      regularCount: students.filter((s) => s.batchType === 'Regular').length,
      lateralCount: students.filter((s) => s.batchType === 'Lateral (-T)').length,
      backlogCount: students.filter((s) => s.batchType === 'Backlog').length,
      standardSemCredits,
      avgCreditsRequired,
      avgCreditsEarned,
      creditAttainmentPct,
      studentsRegisteredFullSem,
      studentsWithFullCredits,
      studentsWithFullCreditsPct:
        totalStudents > 0 ? Number(((studentsWithFullCredits / totalStudents) * 100).toFixed(1)) : 0,
      studentsWithMaxSemCredits,
      maxCreditsPerStudent,
      studentsWithZeroCredits,
      allClearCount,
      allClearPct: totalStudents > 0 ? Number(((allClearCount / totalStudents) * 100).toFixed(1)) : 0,
      studentsWithFCount,
      studentsWithNeCount,
      avgSgpa,
      avgCgpa,
      highestSgpa: sgpaValues.length > 0 ? Math.max(...sgpaValues) : 0,
      highestCgpa: cgpaValues.length > 0 ? Math.max(...cgpaValues) : 0,
    },
  };
}

function pdfGradeBarRgb(symbol: string): [number, number, number] {
  switch (symbol) {
    case 'S':
    case 'O':
      return [5, 150, 105];
    case 'A+':
    case 'A':
      return [13, 148, 136];
    case 'B+':
    case 'B':
      return [37, 99, 235];
    case 'C+':
    case 'C':
      return [2, 132, 199];
    case 'D':
      return [99, 102, 241];
    case 'E':
    case 'Pass':
      return [100, 116, 139];
    case 'F':
      return [225, 29, 72];
    case 'NE':
      return [245, 158, 11];
    default:
      return [203, 213, 225];
  }
}

export function createAnalysisPdfDoc(
  analysis: DatasetResultAnalysis,
  options?: {
    includeAuditSubjects?: boolean;
    creditViewMode?: 'earned' | 'required';
    selectedGradeSubject?: string;
    studentsToExport?: AnalyzedStudentRow[];
  }
): jsPDF {
  const includeAudit = options?.includeAuditSubjects ?? false;
  const creditViewMode = options?.creditViewMode ?? 'earned';
  const selectedGradeSubject = options?.selectedGradeSubject ?? 'ALL_CORE';
  const tableStudents = options?.studentsToExport ?? analysis.students;

  const doc = new jsPDF({
    orientation: 'landscape',
    unit: 'mm',
    format: 'a4',
  });

  const pageW = doc.internal.pageSize.getWidth(); // 297
  const pageH = doc.internal.pageSize.getHeight(); // 210
  const margin = 10;
  const contentW = pageW - margin * 2;
  const { overview } = analysis;

  // Background tint matching slate-50
  doc.setFillColor(248, 250, 252);
  doc.rect(0, 0, pageW, pageH, 'F');

  // --- Header Card ---
  let y = 10;
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(margin, y, contentW, 17, 1.5, 1.5, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.setTextColor(15, 23, 42);
  doc.text('Student Grade & Credit Result Analysis', margin + 4, y + 7);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8);
  doc.setTextColor(100, 116, 139);
  const coreCount = analysis.subjects.filter((s) => s.isCore).length;
  doc.text(
    `${analysis.datasetName}  ·  ${overview.totalStudents} students  ·  ${overview.standardSemCredits} credits per semester  ·  ${coreCount} core & lab subjects`,
    margin + 4,
    y + 13
  );
  doc.text(
    `Generated ${new Date().toLocaleDateString()}`,
    pageW - margin - 4,
    y + 13,
    { align: 'right' }
  );

  y += 20.5;

  // --- 4 KPI Cards ---
  const gap = 3.5;
  const kpiW = (contentW - gap * 3) / 4;
  const kpiH = 19;
  const kpis = [
    {
      label: 'Total Cohort',
      val: String(overview.totalStudents),
      sub: `${overview.regularCount} Regular · ${overview.lateralCount} Lateral · ${overview.backlogCount} Backlog`,
      accent: false,
    },
    {
      label: 'Semester Credits (Per Student)',
      val: `${overview.standardSemCredits} Cr  (Avg: ${overview.avgCreditsEarned})`,
      sub: `${overview.studentsRegisteredFullSem} full ${overview.maxCreditsPerStudent} Cr · ${overview.creditAttainmentPct}% avg`,
      accent: false,
    },
    {
      label: 'Full Credit Attainment',
      val: `${overview.studentsWithFullCredits} / ${overview.totalStudents} (${overview.studentsWithFullCreditsPct}%)`,
      sub: `${overview.studentsWithMaxSemCredits} earned ${overview.maxCreditsPerStudent} Cr · ${overview.studentsWithZeroCredits} earned 0 Cr`,
      accent: true,
    },
    {
      label: 'Mean SGPA & CGPA',
      val: `${overview.avgSgpa.toFixed(2)} SGPA · ${overview.avgCgpa.toFixed(2)} CGPA`,
      sub: `Top score: ${overview.highestSgpa.toFixed(2)} SGPA · ${overview.highestCgpa.toFixed(2)} CGPA`,
      accent: false,
    },
  ];

  kpis.forEach((k, idx) => {
    const kx = margin + idx * (kpiW + gap);
    doc.setFillColor(255, 255, 255);
    doc.setDrawColor(226, 232, 240);
    doc.roundedRect(kx, y, kpiW, kpiH, 1.5, 1.5, 'FD');

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(100, 116, 139);
    doc.text(k.label, kx + 3.5, y + 5.2);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10.5);
    if (k.accent) doc.setTextColor(4, 120, 87);
    else doc.setTextColor(15, 23, 42);
    doc.text(k.val, kx + 3.5, y + 11.4);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.8);
    doc.setTextColor(100, 116, 139);
    doc.text(k.sub, kx + 3.5, y + 16.2);
  });

  y += kpiH + 4;

  // --- Visualizations Row 1: Credits Distribution (Left 42%) + Subject-Wise Pass Rate (Right 58%) ---
  const row1H = 74;
  const leftW = contentW * 0.41;
  const rightW = contentW - leftW - gap;
  const rightX = margin + leftW + gap;

  // Left Panel: Student Credits Distribution
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(margin, y, leftW, row1H, 1.5, 1.5, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text(
    `Student Credits Distribution (${creditViewMode === 'earned' ? 'Earned' : 'Required'})`,
    margin + 4,
    y + 6.5
  );
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7);
  doc.setTextColor(100, 116, 139);
  doc.text(
    `Per-student credits out of ${overview.standardSemCredits} semester credits.`,
    margin + 4,
    y + 11
  );

  const buckets = creditViewMode === 'earned' ? analysis.creditBuckets : analysis.requiredCreditBuckets;
  const maxBucket = Math.max(...buckets.map((b) => b.count), 1);
  let by = y + 16.5;
  buckets.slice(0, 5).forEach((b) => {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.setTextColor(51, 65, 85);
    doc.text(b.label, margin + 4, by);
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(15, 23, 42);
    doc.text(`${b.count} (${b.pct}%)`, margin + leftW - 4, by, { align: 'right' });

    const trackW = leftW - 8;
    doc.setFillColor(241, 245, 249);
    doc.roundedRect(margin + 4, by + 1.5, trackW, 2.5, 0.5, 0.5, 'F');
    if (b.count > 0) {
      const fillW = Math.max(2, (b.count / maxBucket) * trackW);
      if (creditViewMode === 'earned') doc.setFillColor(37, 99, 235);
      else doc.setFillColor(51, 65, 85);
      doc.roundedRect(margin + 4, by + 1.5, fillW, 2.5, 0.5, 0.5, 'F');
    }
    by += 9.2;
  });

  // Bottom mini metrics on Left Panel
  doc.setDrawColor(241, 245, 249);
  doc.line(margin + 4, y + row1H - 11, margin + leftW - 4, y + row1H - 11);
  const footCols = [
    { label: 'All Clear', val: `${overview.allClearCount} (${overview.allClearPct}%)`, color: [4, 120, 87] as [number, number, number] },
    { label: 'With Fail (F)', val: `${overview.studentsWithFCount} students`, color: [190, 18, 60] as [number, number, number] },
    { label: 'With NE', val: `${overview.studentsWithNeCount} students`, color: [180, 83, 9] as [number, number, number] },
  ];
  footCols.forEach((fc, idx) => {
    const fx = margin + 4 + idx * ((leftW - 8) / 3);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.8);
    doc.setTextColor(100, 116, 139);
    doc.text(fc.label, fx, y + row1H - 6.8);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.8);
    doc.setTextColor(fc.color[0], fc.color[1], fc.color[2]);
    doc.text(fc.val, fx, y + row1H - 2.6);
  });

  // Right Panel: Subject-Wise Pass Rate & Student Counts
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(rightX, y, rightW, row1H, 1.5, 1.5, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text('Subject-Wise Pass Rate & Student Counts', rightX + 4, y + 6.5);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7);
  doc.setTextColor(100, 116, 139);
  doc.text('Pass % computed among appeared students (Pass / (Pass + Fail)).', rightX + 4, y + 11);

  const chartSubjects = (includeAudit
    ? analysis.subjectSummaries
    : analysis.subjectSummaries.filter((s) => s.isCore)
  ).slice(0, 10);

  let sy = y + 16;
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(6.8);
  doc.setTextColor(100, 116, 139);
  doc.text('Subject', rightX + 4, sy);
  doc.text('Cr', rightX + 54, sy, { align: 'right' });
  doc.text('Outcome Split', rightX + 58, sy);
  doc.text('Pass', rightX + 108, sy, { align: 'right' });
  doc.text('Fail', rightX + 120, sy, { align: 'right' });
  doc.text('NE/Abs', rightX + 135, sy, { align: 'right' });
  doc.text('Pass %', rightX + rightW - 4, sy, { align: 'right' });

  doc.setDrawColor(226, 232, 240);
  doc.line(rightX + 4, sy + 1.5, rightX + rightW - 4, sy + 1.5);
  sy += 5.3;

  const subjStep = Math.min(6.2, (row1H - 25) / Math.max(chartSubjects.length, 1));
  chartSubjects.forEach((subj) => {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(15, 23, 42);
    doc.text(subj.code, rightX + 4, sy);

    doc.setFont('helvetica', 'normal');
    doc.setTextColor(71, 85, 105);
    const shortLabel = subj.shortName.length > 15 ? subj.shortName.slice(0, 14) + '…' : subj.shortName;
    doc.text(shortLabel, rightX + 17, sy);

    doc.text(String(subj.credits), rightX + 54, sy, { align: 'right' });

    // Stacked progress bar
    const barX = rightX + 58;
    const barW = 36;
    const tot = subj.totalStudents || 1;
    doc.setFillColor(241, 245, 249);
    doc.rect(barX, sy - 2.3, barW, 2.3, 'F');
    let curX = barX;
    const segs: Array<[number, [number, number, number]]> = [
      [subj.passedCount, [5, 150, 105]],
      [subj.failedCount, [244, 63, 94]],
      [subj.neCount, [251, 191, 36]],
      [subj.absentCount, [203, 213, 225]],
    ];
    segs.forEach(([cnt, rgb]) => {
      if (cnt <= 0) return;
      const w = (cnt / tot) * barW;
      doc.setFillColor(rgb[0], rgb[1], rgb[2]);
      doc.rect(curX, sy - 2.3, w, 2.3, 'F');
      curX += w;
    });

    doc.setFont('helvetica', 'bold');
    doc.setTextColor(4, 120, 87);
    doc.text(String(subj.passedCount), rightX + 108, sy, { align: 'right' });
    doc.setFont('helvetica', 'normal');
    doc.setTextColor(190, 18, 60);
    doc.text(String(subj.failedCount), rightX + 120, sy, { align: 'right' });
    doc.setTextColor(100, 116, 139);
    doc.text(String(subj.neCount + subj.absentCount), rightX + 135, sy, { align: 'right' });
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(15, 23, 42);
    doc.text(`${subj.passPctOfAppeared}%`, rightX + rightW - 4, sy, { align: 'right' });

    sy += subjStep;
  });

  y += row1H + 4;

  // --- Visualizations Row 2: Grade Distribution (Left 58%) + SGPA Bands & Top 5 (Right 42%) ---
  const row2H = 68;
  const gLeftW = contentW * 0.58;
  const gRightW = contentW - gLeftW - gap;
  const gRightX = margin + gLeftW + gap;

  // Left Panel: Grade Distribution Bar Chart
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(margin, y, gLeftW, row2H, 1.5, 1.5, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  const gradeScopeLabel =
    selectedGradeSubject === 'ALL_CORE' ? 'All Core Subjects' : selectedGradeSubject;
  doc.text(`Grade Distribution & Percentages (${gradeScopeLabel})`, margin + 4, y + 6.5);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7);
  doc.setTextColor(100, 116, 139);
  doc.text('Letter grade counts and percentages across evaluated core courses.', margin + 4, y + 11);

  const gradeCounts =
    selectedGradeSubject === 'ALL_CORE'
      ? analysis.overallCoreGradeCounts
      : analysis.subjectSummaries.find((s) => s.code === selectedGradeSubject)?.gradeCounts ??
        analysis.overallCoreGradeCounts;
  const gradeTot = Object.values(gradeCounts).reduce((a, b) => a + b, 0);
  const gradeItems = analysis.activeGradeOrder
    .map((sym) => ({
      sym,
      label: sym === 'ABS' ? 'Absent' : sym,
      count: gradeCounts[sym] ?? 0,
      pct: gradeTot > 0 ? Number((((gradeCounts[sym] ?? 0) / gradeTot) * 100).toFixed(1)) : 0,
    }))
    .filter((i) => i.count > 0 || ['S', 'A', 'B', 'C', 'D', 'E', 'F', 'NE'].includes(i.sym));

  const maxGradeCnt = Math.max(...gradeItems.map((i) => i.count), 1);
  const baseLineY = y + row2H - 9;
  const maxBarH = row2H - 28;
  const slotW = (gLeftW - 10) / Math.max(gradeItems.length, 1);

  doc.setDrawColor(226, 232, 240);
  doc.line(margin + 5, baseLineY, margin + gLeftW - 5, baseLineY);

  gradeItems.forEach((item, idx) => {
    const cx = margin + 5 + idx * slotW + slotW / 2;
    const barW = Math.min(11, slotW * 0.62);
    const barH = item.count > 0 ? Math.max(2, (item.count / maxGradeCnt) * maxBarH) : 0;
    const rgb = pdfGradeBarRgb(item.sym);

    if (barH > 0) {
      doc.setFillColor(rgb[0], rgb[1], rgb[2]);
      doc.roundedRect(cx - barW / 2, baseLineY - barH, barW, barH, 0.7, 0.7, 'F');
    }

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(51, 65, 85);
    doc.text(String(item.count), cx, baseLineY - barH - 3.6, { align: 'center' });
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6);
    doc.setTextColor(100, 116, 139);
    doc.text(`${item.pct}%`, cx, baseLineY - barH - 1.1, { align: 'center' });

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.2);
    doc.setTextColor(15, 23, 42);
    doc.text(item.label, cx, baseLineY + 4.3, { align: 'center' });
  });

  // Right Panel: SGPA Performance Bands & Top 5 Performers
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(gRightX, y, gRightW, row2H, 1.5, 1.5, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text('SGPA Bands & Top 5 Performers', gRightX + 4, y + 6.5);

  const maxSgpaCnt = Math.max(...analysis.sgpaBands.map((b) => b.count), 1);
  let sgy = y + 11.5;
  analysis.sgpaBands.forEach((band) => {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.6);
    doc.setTextColor(51, 65, 85);
    doc.text(band.label, gRightX + 4, sgy);
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(15, 23, 42);
    doc.text(`${band.count} (${band.pct}%)`, gRightX + gRightW - 4, sgy, { align: 'right' });

    const tw = gRightW - 8;
    doc.setFillColor(241, 245, 249);
    doc.rect(gRightX + 4, sgy + 1, tw, 1.6, 'F');
    if (band.count > 0) {
      doc.setFillColor(30, 41, 59);
      doc.rect(gRightX + 4, sgy + 1, Math.max(1.5, (band.count / maxSgpaCnt) * tw), 1.6, 'F');
    }
    sgy += 5.4;
  });

  // Top 5 Performers inside Right Panel
  const top5 = [...analysis.students]
    .filter((s) => s.sgpa !== null && s.creditsRequired >= Math.min(20, overview.standardSemCredits))
    .sort((a, b) => (b.sgpa ?? 0) - (a.sgpa ?? 0) || (b.cgpa ?? 0) - (a.cgpa ?? 0))
    .slice(0, 5);

  if (top5.length > 0) {
    doc.setDrawColor(226, 232, 240);
    doc.line(gRightX + 4, sgy + 0.5, gRightX + gRightW - 4, sgy + 0.5);
    sgy += 4.2;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(71, 85, 105);
    doc.text('Top 5 Semester Performers', gRightX + 4, sgy);
    sgy += 3.8;
    top5.forEach((stu, i) => {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(6.5);
      doc.setTextColor(15, 23, 42);
      const lineName = stu.name.length > 22 ? stu.name.slice(0, 21) + '…' : stu.name;
      doc.text(`${i + 1}. ${stu.usn}  ${lineName}`, gRightX + 4, sgy);
      doc.setFont('helvetica', 'bold');
      doc.setTextColor(4, 120, 87);
      doc.text(`${stu.sgpa?.toFixed(2)} SGPA`, gRightX + gRightW - 4, sgy, { align: 'right' });
      sgy += 3.8;
    });
  }

  // Grading System Footer Strip on Page 1
  const legY = y + row2H + 3.5;
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(margin, legY, contentW, 9, 1.2, 1.2, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7);
  doc.setTextColor(51, 65, 85);
  doc.text('Grading Reference:', margin + 4, legY + 5.7);
  doc.setFont('helvetica', 'normal');
  doc.setTextColor(100, 116, 139);
  doc.text(
    'S/O = Outstanding (10)  ·  A+/A = Excellent (9)  ·  B+/B = Very Good (8)  ·  C+/C = Good (7)  ·  D = Average (6)  ·  E = Pass (4)  ·  F = Fail  ·  NE = Not Eligible  ·  Empty = Absent',
    margin + 31,
    legY + 5.7
  );

  // --- Page 2+: Complete Student-Wise Marks & Credit Analyzation Table ---
  doc.addPage('a4', 'landscape');

  const activeSubjects = includeAudit
    ? analysis.subjects
    : analysis.subjects.filter((s) => s.isCore);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  doc.setTextColor(15, 23, 42);
  doc.text(
    `Student-Wise Marks & Credit Analyzation (${tableStudents.length} students)`,
    margin,
    12
  );
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.5);
  doc.setTextColor(100, 116, 139);
  doc.text(
    `${analysis.datasetName}  ·  Grade & Grade Points per subject (empty cells shown as Absent)`,
    margin,
    16.5
  );

  const headRow = [
    'Sl',
    'Student',
    ...activeSubjects.map((s) => `${s.code}\n${s.shortName} (${s.credits}Cr)`),
    'Req\nCr',
    'Earned\nCr',
    'SGPA',
    'CGPA',
    'Overall Result',
  ];

  const bodyRows = tableStudents.map((stu) => [
    String(stu.slNo),
    `${stu.name}\n${stu.usn}${stu.batchType !== 'Regular' ? ` · ${stu.batchType}` : ''}`,
    ...activeSubjects.map((s) => {
      const cell = stu.subjects[s.code];
      if (cell.interpretation.outcome === 'absent') return 'Absent';
      return cell.gradePoints !== null
        ? `${cell.interpretation.label} ${cell.gradePoints}`
        : cell.interpretation.label;
    }),
    String(stu.creditsRequired),
    String(stu.creditsEarned),
    stu.sgpa !== null ? stu.sgpa.toFixed(2) : '—',
    stu.cgpa !== null ? stu.cgpa.toFixed(2) : '—',
    `${stu.overallStatus}${stu.failedCount > 0 ? ` (${stu.failedCount}F)` : ''}${
      stu.neCount > 0 ? ` (${stu.neCount}NE)` : ''
    }\n${stu.overallStanding}`,
  ]);

  const subjectStartIdx = 2;
  const subjectEndIdx = 2 + activeSubjects.length - 1;
  const reqCrIdx = subjectEndIdx + 1;
  const earnedCrIdx = subjectEndIdx + 2;
  const sgpaIdx = subjectEndIdx + 3;
  const cgpaIdx = subjectEndIdx + 4;
  const overallIdx = subjectEndIdx + 5;

  autoTable(doc, {
    startY: 19.5,
    margin: { left: margin, right: margin, top: 12, bottom: 12 },
    head: [headRow],
    body: bodyRows,
    theme: 'grid',
    styles: {
      font: 'helvetica',
      fontSize: activeSubjects.length > 9 ? 6.2 : 6.8,
      cellPadding: { top: 1.6, right: 1.5, bottom: 1.6, left: 1.5 },
      lineColor: [226, 232, 240],
      lineWidth: 0.15,
      textColor: [30, 41, 59],
      valign: 'middle',
      overflow: 'linebreak',
    },
    headStyles: {
      fillColor: [248, 250, 252],
      textColor: [15, 23, 42],
      fontStyle: 'bold',
      fontSize: activeSubjects.length > 9 ? 6.0 : 6.5,
      halign: 'left',
    },
    alternateRowStyles: {
      fillColor: [250, 252, 255],
    },
    columnStyles: {
      0: { cellWidth: 8, halign: 'center', textColor: [100, 116, 139] },
      1: { cellWidth: activeSubjects.length > 9 ? 36 : 42 },
      [reqCrIdx]: { cellWidth: 10, halign: 'right' },
      [earnedCrIdx]: { cellWidth: 11, halign: 'right', fontStyle: 'bold' },
      [sgpaIdx]: { cellWidth: 11, halign: 'right', fontStyle: 'bold' },
      [cgpaIdx]: { cellWidth: 11, halign: 'right' },
      [overallIdx]: { cellWidth: activeSubjects.length > 9 ? 28 : 32 },
    },
    didParseCell(data) {
      if (data.section !== 'body') return;
      const col = data.column.index;
      const rawText = String(data.cell.raw ?? '');
      if (col >= subjectStartIdx && col <= subjectEndIdx) {
        data.cell.styles.halign = 'center';
        if (rawText === 'Absent') {
          data.cell.styles.textColor = [148, 163, 184];
        } else if (rawText.startsWith('F ') || rawText === 'F') {
          data.cell.styles.textColor = [190, 18, 60];
          data.cell.styles.fontStyle = 'bold';
        } else if (rawText === 'NE') {
          data.cell.styles.textColor = [180, 83, 9];
          data.cell.styles.fontStyle = 'bold';
        } else {
          data.cell.styles.textColor = [4, 120, 87];
          data.cell.styles.fontStyle = 'bold';
        }
      }
      if (col === overallIdx) {
        if (rawText.startsWith('All Clear') || rawText.startsWith('Audit')) {
          data.cell.styles.textColor = [4, 120, 87];
        } else if (rawText.startsWith('Has Backlogs')) {
          data.cell.styles.textColor = [190, 18, 60];
        } else {
          data.cell.styles.textColor = [180, 83, 9];
        }
      }
    },
  });

  // Page numbering footer across all pages
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7);
    doc.setTextColor(148, 163, 184);
    doc.text(
      `ClarifySQL Result Analysis · ${analysis.datasetName}`,
      margin,
      pageH - 4.5
    );
    doc.text(`Page ${p} of ${totalPages}`, pageW - margin, pageH - 4.5, {
      align: 'right',
    });
  }

  return doc;
}

export function exportAnalysisPdf(
  analysis: DatasetResultAnalysis,
  options?: {
    includeAuditSubjects?: boolean;
    creditViewMode?: 'earned' | 'required';
    selectedGradeSubject?: string;
    studentsToExport?: AnalyzedStudentRow[];
  }
): void {
  const doc = createAnalysisPdfDoc(analysis, options);
  const slug = analysis.datasetId.replace(/[^a-z0-9_-]/gi, '_');
  doc.save(`${slug}_result_analysis.pdf`);
}
