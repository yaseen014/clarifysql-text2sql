import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  PageBreak,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import * as XLSX from 'xlsx';
import type { DatasetMetadata } from '../types/text2sql';

export type GradeOutcome = 'pass' | 'fail' | 'ne' | 'absent';

export const SUBJECT_MATRIX_GRADES = [
  'O',
  'A+',
  'A',
  'B+',
  'B',
  'C+',
  'C',
  'D',
  'F',
  'NE',
  'NA',
] as const;

export type SubjectMatrixGradeKey = (typeof SUBJECT_MATRIX_GRADES)[number];

export interface GradeInterpretation {
  symbol: string;
  matrixKey: SubjectMatrixGradeKey;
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
  hasAuditPass: boolean;
  matrixCounts: Record<SubjectMatrixGradeKey, number>;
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
  hasSGrades: boolean;
  subjects: SubjectDefinition[];
  students: AnalyzedStudentRow[];
  subjectSummaries: SubjectAnalysisSummary[];
  creditBuckets: DistributionBucket[];
  requiredCreditBuckets: DistributionBucket[];
  sgpaBands: DistributionBucket[];
  activeGradeOrder: SubjectMatrixGradeKey[];
  overallCoreGradeCounts: Record<string, number>;
  overallCoreGradeTotal: number;
  overview: {
    totalStudents: number;
    regularCount: number;
    lateralCount: number;
    backlogCount: number;
    standardSemCredits: number;
    totalCreditsRegistered: number;
    totalCreditsAcquired: number;
    semesterCreditPassPct: number;
    registeredStudentsCount: number;
    fullPassStudentsCount: number;
    semesterStudentPassPct: number;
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
  { symbol: 'O (or S)', meaning: 'Outstanding', points: '10', outcome: 'pass' },
  { symbol: 'A+', meaning: 'Excellent', points: '9', outcome: 'pass' },
  { symbol: 'A', meaning: 'Very Good', points: '8', outcome: 'pass' },
  { symbol: 'B+', meaning: 'Good', points: '7', outcome: 'pass' },
  { symbol: 'B', meaning: 'Above Average', points: '6', outcome: 'pass' },
  { symbol: 'C+', meaning: 'Average', points: '5.5', outcome: 'pass' },
  { symbol: 'C', meaning: 'Satisfactory', points: '5', outcome: 'pass' },
  { symbol: 'D', meaning: 'Pass', points: '4', outcome: 'pass' },
  { symbol: 'Pass', meaning: 'Cleared (Audit Course)', points: '0 Cr', outcome: 'pass' },
  { symbol: 'F', meaning: 'Fail', points: '0', outcome: 'fail' },
  { symbol: 'NE', meaning: 'Not Eligible', points: '—', outcome: 'ne' },
  { symbol: 'NA', meaning: 'Not Appeared / Absent (Empty cell)', points: '—', outcome: 'absent' },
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
  'PASS', 'P', 'PP', 'FAIL', 'AB', 'ABS', 'ABSENT', 'NA', 'N/A', 'NOT APPEARED',
]);

const NON_SUBJECT_COLUMN_REGEX =
  /^(sl_no|sno|sr_no|serial_no|slno|usn|univ_seat_no|university_seat_no|university_seat_number|student_id|roll_no|reg_no|register_no|registration_no|hall_ticket|name|full_name|student_name|candidate_name|batch|section|sem|semester|branch|dept|department|gender|scholarship_status|result|overall_result|status|overall_status|remarks|ack_no|sgpa|cgpa|gpa|sem_gpa|semester_gpa|cuml_gpa|tgp_prev|tcre_prev|cuml_points|cuml_credits|cuml_reg_credits|credits_acquired.*|credits_registered.*|credits_earned.*|credits_required.*|crdt_acq.*|crdt_regd.*|registered_credits|acquired_credits|earned_credits|required_credits|total_credits.*|percentage|pct)$/i;

export function interpretGradeSymbol(raw: string | number | null | undefined): GradeInterpretation {
  if (raw === null || raw === undefined) {
    return {
      symbol: 'NA',
      matrixKey: 'NA',
      label: 'NA',
      meaning: 'Not Appeared / Absent',
      scalePoints10: null,
      outcome: 'absent',
    };
  }
  const str = String(raw).trim();
  if (!str) {
    return {
      symbol: 'NA',
      matrixKey: 'NA',
      label: 'NA',
      meaning: 'Not Appeared / Absent',
      scalePoints10: null,
      outcome: 'absent',
    };
  }

  const upper = str.toUpperCase().replace(/\s+/g, ' ');
  switch (upper) {
    case 'O':
      return { symbol: 'O', matrixKey: 'O', label: 'O', meaning: 'Outstanding', scalePoints10: 10, outcome: 'pass' };
    case 'S':
      return { symbol: 'S', matrixKey: 'O', label: 'S', meaning: 'Outstanding (S)', scalePoints10: 10, outcome: 'pass' };
    case 'A+':
      return { symbol: 'A+', matrixKey: 'A+', label: 'A+', meaning: 'Excellent (A+)', scalePoints10: 9, outcome: 'pass' };
    case 'A':
      return { symbol: 'A', matrixKey: 'A', label: 'A', meaning: 'Very Good (A)', scalePoints10: 8, outcome: 'pass' };
    case 'B+':
      return { symbol: 'B+', matrixKey: 'B+', label: 'B+', meaning: 'Good (B+)', scalePoints10: 7, outcome: 'pass' };
    case 'B':
      return { symbol: 'B', matrixKey: 'B', label: 'B', meaning: 'Above Average (B)', scalePoints10: 6, outcome: 'pass' };
    case 'C+':
      return { symbol: 'C+', matrixKey: 'C+', label: 'C+', meaning: 'Average (C+)', scalePoints10: 5.5, outcome: 'pass' };
    case 'C':
      return { symbol: 'C', matrixKey: 'C', label: 'C', meaning: 'Satisfactory (C)', scalePoints10: 5, outcome: 'pass' };
    case 'D':
      return { symbol: 'D', matrixKey: 'D', label: 'D', meaning: 'Pass (D)', scalePoints10: 4, outcome: 'pass' };
    case 'E':
      // Legacy 2018-scheme passing grade maps into lowest passing grade bucket D in updated D->F scale
      return { symbol: 'D', matrixKey: 'D', label: 'D', meaning: 'Pass (Legacy E → D)', scalePoints10: 4, outcome: 'pass' };
    case 'PASS':
    case 'P':
    case 'PP':
      return { symbol: 'Pass', matrixKey: 'D', label: 'Pass', meaning: 'Cleared (Audit)', scalePoints10: null, outcome: 'pass' };
    case 'F':
    case 'FAIL':
      return { symbol: 'F', matrixKey: 'F', label: 'F', meaning: 'Fail', scalePoints10: 0, outcome: 'fail' };
    case 'NE':
      return { symbol: 'NE', matrixKey: 'NE', label: 'NE', meaning: 'Not Eligible', scalePoints10: null, outcome: 'ne' };
    case 'NA':
    case 'N/A':
    case 'NOT APPEARED':
    case 'AB':
    case 'ABS':
    case 'ABSENT':
      return {
        symbol: 'NA',
        matrixKey: 'NA',
        label: 'NA',
        meaning: 'Not Appeared / Absent',
        scalePoints10: null,
        outcome: 'absent',
      };
    default:
      return { symbol: str, matrixKey: 'D', label: str, meaning: str, scalePoints10: null, outcome: 'pass' };
  }
}

export function isResultAnalysisDataset(dataset: DatasetMetadata | null | undefined): boolean {
  if (!dataset) return false;
  if (dataset.id === 'msrit_cse_sem3_results_2022') return true;
  const cols = dataset.columns;
  if (cols.some((c) => c.name === 'cs32_data_structures_grade')) return true;

  const hasAcademicMetric = cols.some((c) =>
    /^(sgpa|cgpa|sem_gpa|credits_acquired|credits_registered|credits_earned|crdt_acq|crdt_regd)/i.test(c.name)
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
    .replace(/[_\s]+(grade|gr|grd)$/i, '')
    .replace(/\(\s*\d+\s*cr(edits?)?\s*\)/gi, '')
    .trim();
  const base = colName.replace(/_(grade|gr|grd)$/i, '').replace(/^col_/, '');

  // Match course code prefix like CS42, CSL47, 21CS42, 22CSL47, BCS301, U24CS301, MATDIP401, AM31
  const codeMatch = base.match(/^((?:\d{2}|[a-z]\d{2})?[a-z]{2,6}\d{2,4}[a-z]?)(?:_(.+))?$/i);
  if (codeMatch) {
    const code = codeMatch[1].toUpperCase();
    const rest = codeMatch[2] ? toTitleCase(codeMatch[2].replace(/_/g, ' ')) : code;
    const cleanOrigTitle = cleanOrig.length > code.length + 1 ? toTitleCase(cleanOrig.replace(/_/g, ' ')) : rest;
    const fullName = cleanOrigTitle.toUpperCase().startsWith(code)
      ? cleanOrigTitle.slice(code.length).replace(/^[\s\-:]+/, '').trim() || rest
      : cleanOrigTitle;
    const shortName = fullName.length > 20 ? fullName.slice(0, 19).trim() + '…' : fullName;
    return { code, name: fullName, shortName };
  }

  const fallbackLabel = toTitleCase((cleanOrig || base).replace(/_/g, ' '));
  const shortCode = base.toUpperCase().slice(0, 12);
  return {
    code: shortCode,
    name: fallbackLabel,
    shortName: fallbackLabel.length > 20 ? fallbackLabel.slice(0, 19).trim() + '…' : fallbackLabel,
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

  // Detect whether column uses legacy 2018 scale (has S or E without plus grades) vs new O/A+/B+ scale
  const seenUpper = new Set<string>();
  for (const row of rows) {
    const val = row[gradeCol];
    if (val !== null && val !== undefined && String(val).trim() !== '') {
      seenUpper.add(String(val).trim().toUpperCase());
    }
  }
  const isLegacySScale =
    (seenUpper.has('S') || seenUpper.has('E')) &&
    !seenUpper.has('A+') &&
    !seenUpper.has('B+') &&
    !seenUpper.has('C+');

  // 2. Infer from GP / Grade points scale across rows (e.g. O/S=10, gp=40 -> 4 Cr)
  if (gpCol) {
    const legacyPoints: Record<string, number> = { S: 10, O: 10, A: 9, B: 8, C: 7, D: 6, E: 4 };
    const creditFreq = new Map<number, number>();
    for (const row of rows) {
      const g = row[gradeCol];
      const gp = toNum(row[gpCol]);
      if (g === null || g === undefined || gp === null || gp <= 0) continue;
      const upper = String(g).trim().toUpperCase();
      const interp = interpretGradeSymbol(g);
      const pts = isLegacySScale ? (legacyPoints[upper] ?? interp.scalePoints10) : interp.scalePoints10;
      if (pts && pts > 0) {
        const ratio = gp / pts;
        const rounded = Math.round(ratio);
        if (rounded >= 1 && rounded <= 6 && Math.abs(ratio - rounded) <= 0.25) {
          creditFreq.set(rounded, (creditFreq.get(rounded) ?? 0) + 1);
        }
      }
    }
    if (creditFreq.size > 0) {
      const bestCredit = Array.from(creditFreq.entries()).sort((a, b) => b[1] - a[1])[0][0];
      const sparseRatio = rows.length > 0 ? nonNullCount / rows.length : 1;
      return { credits: bestCredit, isCore: sparseRatio >= 0.2 };
    }
  }

  // 3. Check if Pass-only / Audit course (MATDIP, AM31, DIP, AUDIT, NCMC)
  let passOnlyCount = 0;
  let letterGradeCount = 0;
  for (const row of rows) {
    const g = row[gradeCol];
    if (g === null || g === undefined || String(g).trim() === '') continue;
    const upper = String(g).trim().toUpperCase();
    if (upper === 'PASS' || upper === 'P' || upper === 'PP') passOnlyCount++;
    else if (KNOWN_GRADE_TOKENS.has(upper)) letterGradeCount++;
  }
  if (/^(MATDIP|AM\d+|DIP|AUDIT|NCMC|BNSK|BYOK|BPEK)/i.test(code) || (passOnlyCount > 0 && letterGradeCount === 0)) {
    return { credits: 0, isCore: false };
  }

  // 4. Lab / Project / Theory heuristic default
  const sparseRatio = rows.length > 0 ? nonNullCount / rows.length : 1;
  if (/L\d+[A-Z]?$/i.test(code) || /\blab\b/i.test(originalName)) {
    return { credits: 1, isCore: sparseRatio >= 0.2 };
  }
  return { credits: 4, isCore: sparseRatio >= 0.2 };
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

  for (let colIdx = 0; colIdx < dataset.columns.length; colIdx++) {
    const col = dataset.columns[colIdx];
    if (col.type !== 'TEXT' || NON_SUBJECT_COLUMN_REGEX.test(col.name)) continue;
    const lower = col.name.toLowerCase();

    const matchesHeaderPattern =
      /_(grade|gr|grd)$/i.test(lower) ||
      /^(sub|subject|course)_?\d*/i.test(lower) ||
      /^(?:col_)?(?:\d{2}|[a-z]\d{2})?[a-z]{2,6}\d{2,4}(?:_|$)/i.test(lower);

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
      gradeValueHits > 0 && (matchesHeaderPattern ? gradePurity >= 0.5 : gradePurity >= 0.75);
    if (!isGradeColumn) continue;

    const base = lower.replace(/_(grade|gr|grd)$/i, '');
    const parsed = parseSubjectCodeAndName(col.name, col.originalName);
    let code = parsed.code;
    if (usedCodes.has(code)) {
      code = `${code}_${detected.length + 1}`;
    }
    usedCodes.add(code);

    const nextCol = dataset.columns[colIdx + 1];
    const gpCandidate =
      dataset.columns.find(
        (c) =>
          (c.type === 'INTEGER' || c.type === 'REAL') &&
          (c.name.toLowerCase() === `${base}_gp` ||
            c.name.toLowerCase() === `${base}_grade_points` ||
            c.name.toLowerCase() === `${base}_pts` ||
            c.name.toLowerCase() === `${base}_points` ||
            c.name.toLowerCase() === `${code.toLowerCase()}_gp`)
      ) ??
      (nextCol &&
      (nextCol.type === 'INTEGER' || nextCol.type === 'REAL') &&
      /^(gp|grade_points?|pts|points?)(_\d+)?$/i.test(nextCol.name)
        ? nextCol
        : undefined);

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

function initMatrixCounts(): Record<SubjectMatrixGradeKey, number> {
  return {
    O: 0,
    'A+': 0,
    A: 0,
    'B+': 0,
    B: 0,
    'C+': 0,
    C: 0,
    D: 0,
    F: 0,
    NE: 0,
    NA: 0,
  };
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
        'This dataset does not contain subject-wise grade columns. Select "MSRIT CSE Sem-3 Grade Report (2022)" or upload any MSRIT semester result CSV/Excel sheet.',
      hasSGrades: false,
      subjects: [],
      students: [],
      subjectSummaries: [],
      creditBuckets: [],
      requiredCreditBuckets: [],
      sgpaBands: [],
      activeGradeOrder: [...SUBJECT_MATRIX_GRADES],
      overallCoreGradeCounts: initMatrixCounts(),
      overallCoreGradeTotal: 0,
      overview: {
        totalStudents: rows.length,
        regularCount: 0,
        lateralCount: 0,
        backlogCount: 0,
        standardSemCredits: 0,
        totalCreditsRegistered: 0,
        totalCreditsAcquired: 0,
        semesterCreditPassPct: 0,
        registeredStudentsCount: 0,
        fullPassStudentsCount: 0,
        semesterStudentPassPct: 0,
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

  const cols = dataset.columns;
  const colNames = new Set(cols.map((c) => c.name));
  const idCol =
    cols.find((c) =>
      /^(usn|univ_seat_no|university_seat_no|university_seat_number|student_id|roll_no|reg_no|register_no|registration_no|hall_ticket)$/i.test(
        c.name
      )
    )?.name ?? cols[0]?.name;
  const nameCol =
    cols.find((c) => /^(name|full_name|student_name|candidate_name)$/i.test(c.name))?.name ??
    cols[1]?.name ??
    idCol;
  const slCol = cols.find((c) => /^(sl_no|sno|sr_no|serial_no|slno)$/i.test(c.name))?.name;
  const reqCreditsCol =
    [
      'credits_registered',
      'crdt_regd_in_crnt_sem',
      'credits_required',
      'required_credits',
      'registered_credits',
      'reg_credits',
    ].find((c) => colNames.has(c)) ??
    cols.find((c) => /^(credits_registered|crdt_regd|credits_required|registered_credits)/i.test(c.name))?.name;
  const earnedCreditsCol =
    [
      'credits_acquired',
      'crdt_acq_in_crnt_sem',
      'credits_earned',
      'earned_credits',
      'acquired_credits',
      'credits_attained',
    ].find((c) => colNames.has(c)) ??
    cols.find((c) => /^(credits_acquired|crdt_acq|credits_earned|acquired_credits)/i.test(c.name))?.name;
  const sgpaCol =
    ['sgpa', 'sem_gpa', 'semester_gpa', 'gpa'].find((c) => colNames.has(c)) ??
    cols.find((c) => /^(sgpa|sem_gpa|semester_gpa)/i.test(c.name))?.name;
  const cgpaCol =
    ['cgpa', 'cuml_gpa', 'cumulative_gpa'].find((c) => colNames.has(c)) ??
    cols.find((c) => /^(cgpa|cuml_gpa)/i.test(c.name))?.name;

  const coreSubjects = subjects.filter((s) => s.isCore);
  let hasSGrades = false;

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
      if (interp.symbol === 'S') hasSGrades = true;

      subjectCells[subj.code] = {
        code: subj.code,
        subjectName: subj.name,
        credits: subj.credits,
        rawGrade,
        gradePoints: gp,
        interpretation: interp,
      };

      if (subj.isCore) {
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
      subjects.reduce(
        (sum, s) => sum + (subjectCells[s.code].interpretation.outcome !== 'absent' ? s.credits : 0),
        0
      );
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

  const activeGradeOrder: SubjectMatrixGradeKey[] = [...SUBJECT_MATRIX_GRADES];
  const overallCoreGradeCounts: Record<string, number> = initMatrixCounts();

  const subjectSummaries: SubjectAnalysisSummary[] = subjects.map((subj) => {
    let passedCount = 0;
    let failedCount = 0;
    let neCount = 0;
    let absentCount = 0;
    let gpSum = 0;
    let gpCount = 0;
    let hasAuditPass = false;
    const matrixCounts = initMatrixCounts();
    const gradeCounts: Record<string, number> = { ...initMatrixCounts(), Pass: 0 };

    for (const stu of students) {
      const cell = stu.subjects[subj.code];
      const mKey = cell.interpretation.matrixKey;
      matrixCounts[mKey] = (matrixCounts[mKey] ?? 0) + 1;
      gradeCounts[mKey] = (gradeCounts[mKey] ?? 0) + 1;
      if (cell.interpretation.symbol === 'Pass') {
        hasAuditPass = true;
        gradeCounts.Pass = (gradeCounts.Pass ?? 0) + 1;
      }

      if (subj.isCore) {
        overallCoreGradeCounts[mKey] = (overallCoreGradeCounts[mKey] ?? 0) + 1;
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
    // Appeared = All passing grades (excluding F, NE, NA) + F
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
      hasAuditPass,
      matrixCounts,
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

  const totalCreditsRegistered = students.reduce((s, st) => s + st.creditsRequired, 0);
  const totalCreditsAcquired = students.reduce((s, st) => s + st.creditsEarned, 0);
  const avgCreditsRequired =
    totalStudents > 0 ? Number((totalCreditsRegistered / totalStudents).toFixed(1)) : 0;
  const avgCreditsEarned =
    totalStudents > 0 ? Number((totalCreditsAcquired / totalStudents).toFixed(1)) : 0;
  const semesterCreditPassPct =
    totalCreditsRegistered > 0
      ? Number(((totalCreditsAcquired / totalCreditsRegistered) * 100).toFixed(1))
      : 0;

  const registeredStudentsCount = students.filter((s) => s.creditsRequired > 0).length;
  const fullPassStudentsCount = students.filter(
    (s) => s.creditsRequired > 0 && s.creditsEarned >= s.creditsRequired
  ).length;
  const semesterStudentPassPct =
    registeredStudentsCount > 0
      ? Number(((fullPassStudentsCount / registeredStudentsCount) * 100).toFixed(1))
      : 0;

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
    hasSGrades,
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
      totalCreditsRegistered,
      totalCreditsAcquired,
      semesterCreditPassPct,
      registeredStudentsCount,
      fullPassStudentsCount,
      semesterStudentPassPct,
      avgCreditsRequired,
      avgCreditsEarned,
      creditAttainmentPct: semesterCreditPassPct,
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
    case 'F':
      return [225, 29, 72];
    case 'NE':
      return [245, 158, 11];
    default:
      return [203, 213, 225];
  }
}

export interface ResultExportOptions {
  includeAuditSubjects?: boolean;
  creditViewMode?: 'earned' | 'required';
  selectedGradeSubject?: string;
  studentsToExport?: AnalyzedStudentRow[];
}

/* -------------------------------------------------------------------------- */
/* Excel (.xlsx) Export                                                       */
/* -------------------------------------------------------------------------- */

export function createAnalysisExcelWorkbook(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
): XLSX.WorkBook {
  const includeAudit = options?.includeAuditSubjects ?? false;
  const activeSubjects = includeAudit
    ? analysis.subjects
    : analysis.subjects.filter((s) => s.isCore);
  const summarySubjects = includeAudit
    ? analysis.subjectSummaries
    : analysis.subjectSummaries.filter((s) => s.isCore);
  const tableStudents = options?.studentsToExport ?? analysis.students;
  const { overview } = analysis;

  const wb = XLSX.utils.book_new();

  // Sheet 1: Subject-Wise Table FIRST, then Overall Pass Percentage Summary (clean & uncluttered)
  const oHeader = analysis.hasSGrades ? 'O (S)' : 'O';
  const sheet1Rows: Array<Array<string | number>> = [
    [`${analysis.datasetName} — Semester Result Analysis`],
    [],
    ['Subject', oHeader, 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'F', 'NE', 'NA', 'Success %'],
  ];

  for (const subj of summarySubjects) {
    sheet1Rows.push([
      `${subj.code} - ${subj.name} (${subj.credits} Cr)`,
      subj.matrixCounts.O,
      subj.matrixCounts['A+'],
      subj.matrixCounts.A,
      subj.matrixCounts['B+'],
      subj.matrixCounts.B,
      subj.matrixCounts['C+'],
      subj.matrixCounts.C,
      subj.matrixCounts.D,
      subj.matrixCounts.F,
      subj.matrixCounts.NE,
      subj.matrixCounts.NA,
      `${subj.passPctOfAppeared}%`,
    ]);
  }

  sheet1Rows.push([]);
  sheet1Rows.push(['Overall Semester Pass Percentage Summary']);
  sheet1Rows.push([
    'Overall Semester Pass % (Credits Acquired / Registered)',
    `${overview.semesterCreditPassPct}%`,
    `${overview.totalCreditsAcquired} / ${overview.totalCreditsRegistered} credits`,
  ]);
  sheet1Rows.push([
    'Full-Credit Student Pass %',
    `${overview.semesterStudentPassPct}%`,
    `${overview.fullPassStudentsCount} / ${overview.registeredStudentsCount} students`,
  ]);
  sheet1Rows.push(['Total Students', overview.totalStudents]);
  sheet1Rows.push([
    'Mean SGPA / CGPA',
    `${overview.avgSgpa.toFixed(2)} / ${overview.avgCgpa.toFixed(2)}`,
    `Highest SGPA: ${overview.highestSgpa.toFixed(2)}`,
  ]);

  const ws1 = XLSX.utils.aoa_to_sheet(sheet1Rows);
  ws1['!cols'] = [
    { wch: 44 },
    { wch: 10 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 6 },
    { wch: 12 },
  ];
  XLSX.utils.book_append_sheet(wb, ws1, 'Result Summary');

  // Sheet 2: Additional Analytics (clean Credits & SGPA distribution only)
  const sheet2Rows: Array<Array<string | number>> = [
    ['Credits Acquired Distribution', 'Students', 'Percentage'],
    ...analysis.creditBuckets.map((b) => [b.label, b.count, `${b.pct}%`]),
    [],
    ['SGPA Performance Bands', 'Students', 'Percentage'],
    ...analysis.sgpaBands.map((b) => [b.label, b.count, `${b.pct}%`]),
  ];
  const ws2 = XLSX.utils.aoa_to_sheet(sheet2Rows);
  ws2['!cols'] = [{ wch: 34 }, { wch: 14 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, ws2, 'Additional Analytics');

  // Sheet 3: Student-Wise Marks
  const stuHeader = [
    'Sl No',
    'USN',
    'Student Name',
    'Batch',
    ...activeSubjects.map((s) => `${s.code} (${s.credits} Cr)`),
    'Credits Registered',
    'Credits Acquired',
    'SGPA',
    'CGPA',
    'Result',
  ];

  const stuRows: Array<Array<string | number>> = [stuHeader];
  for (const stu of tableStudents) {
    stuRows.push([
      stu.slNo,
      stu.usn,
      stu.name,
      stu.batchType,
      ...activeSubjects.map((s) => {
        const cell = stu.subjects[s.code];
        if (cell.interpretation.outcome === 'absent') return 'NA';
        return cell.gradePoints !== null
          ? `${cell.interpretation.label} (${cell.gradePoints})`
          : cell.interpretation.label;
      }),
      stu.creditsRequired,
      stu.creditsEarned,
      stu.sgpa !== null ? Number(stu.sgpa.toFixed(2)) : '—',
      stu.cgpa !== null ? Number(stu.cgpa.toFixed(2)) : '—',
      stu.overallStatus,
    ]);
  }

  const ws3 = XLSX.utils.aoa_to_sheet(stuRows);
  ws3['!cols'] = [
    { wch: 7 },
    { wch: 14 },
    { wch: 28 },
    { wch: 12 },
    ...activeSubjects.map(() => ({ wch: 14 })),
    { wch: 18 },
    { wch: 16 },
    { wch: 9 },
    { wch: 9 },
    { wch: 20 },
  ];
  XLSX.utils.book_append_sheet(wb, ws3, 'Student-Wise Marks');

  return wb;
}

export function exportAnalysisExcel(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
): void {
  const wb = createAnalysisExcelWorkbook(analysis, options);
  const slug = analysis.datasetId.replace(/[^a-z0-9_-]/gi, '_');
  XLSX.writeFile(wb, `${slug}_result_analysis.xlsx`);
}

/* -------------------------------------------------------------------------- */
/* Word (.docx) Export                                                        */
/* -------------------------------------------------------------------------- */

function makeDocCell(
  text: string,
  opts?: {
    bold?: boolean;
    fill?: string;
    color?: string;
    align?: (typeof AlignmentType)[keyof typeof AlignmentType];
    fontSize?: number;
  }
): TableCell {
  const borderSpec = { style: BorderStyle.SINGLE, size: 4, color: 'D1D5DB' };
  return new TableCell({
    shading: opts?.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
    margins: { top: 90, bottom: 90, left: 110, right: 110 },
    borders: {
      top: borderSpec,
      bottom: borderSpec,
      left: borderSpec,
      right: borderSpec,
    },
    children: [
      new Paragraph({
        alignment: opts?.align ?? AlignmentType.LEFT,
        spacing: { before: 0, after: 0 },
        children: [
          new TextRun({
            text,
            bold: opts?.bold ?? false,
            size: opts?.fontSize ?? 19,
            color: opts?.color ?? '111827',
            font: 'Calibri',
          }),
        ],
      }),
    ],
  });
}

export function createAnalysisWordDocument(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
): Document {
  const includeAudit = options?.includeAuditSubjects ?? false;
  const summarySubjects = includeAudit
    ? analysis.subjectSummaries
    : analysis.subjectSummaries.filter((s) => s.isCore);
  const activeSubjects = includeAudit
    ? analysis.subjects
    : analysis.subjects.filter((s) => s.isCore);
  const tableStudents = options?.studentsToExport ?? analysis.students;
  const { overview } = analysis;
  const oHeader = analysis.hasSGrades ? 'O (S)' : 'O';

  // Clean UI-matched Semester Pass Percentage Overview Strip
  const passSummaryTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          makeDocCell('Overall Semester Pass %', { bold: true, fill: 'F8FAFC', color: '334155', fontSize: 18 }),
          makeDocCell('Credits Acquired / Registered', { bold: true, fill: 'F8FAFC', color: '334155', fontSize: 18 }),
          makeDocCell('Full-Credit Student Pass %', { bold: true, fill: 'F8FAFC', color: '334155', fontSize: 18 }),
          makeDocCell('Mean SGPA / CGPA', { bold: true, fill: 'F8FAFC', color: '334155', fontSize: 18 }),
        ],
      }),
      new TableRow({
        children: [
          makeDocCell(`${overview.semesterCreditPassPct}%`, { bold: true, fontSize: 26, color: '047857' }),
          makeDocCell(
            `${overview.totalCreditsAcquired.toLocaleString()} / ${overview.totalCreditsRegistered.toLocaleString()}`,
            { bold: true, fontSize: 22 }
          ),
          makeDocCell(
            `${overview.semesterStudentPassPct}% (${overview.fullPassStudentsCount}/${overview.registeredStudentsCount})`,
            { bold: true, fontSize: 22 }
          ),
          makeDocCell(`${overview.avgSgpa.toFixed(2)} / ${overview.avgCgpa.toFixed(2)}`, { bold: true, fontSize: 22 }),
        ],
      }),
    ],
  });

  // Clean 13-Column Subject-Wise Grade Counts & Success % Table (easy for faculty to resize/edit)
  const subjectHeaderLabels = [
    { label: 'Subject', align: AlignmentType.LEFT },
    { label: oHeader, align: AlignmentType.CENTER },
    { label: 'A+', align: AlignmentType.CENTER },
    { label: 'A', align: AlignmentType.CENTER },
    { label: 'B+', align: AlignmentType.CENTER },
    { label: 'B', align: AlignmentType.CENTER },
    { label: 'C+', align: AlignmentType.CENTER },
    { label: 'C', align: AlignmentType.CENTER },
    { label: 'D', align: AlignmentType.CENTER },
    { label: 'F', align: AlignmentType.CENTER },
    { label: 'NE', align: AlignmentType.CENTER },
    { label: 'NA', align: AlignmentType.CENTER },
    { label: 'Success %', align: AlignmentType.RIGHT },
  ];

  const subjectTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: subjectHeaderLabels.map((h) =>
          makeDocCell(h.label, {
            bold: true,
            fill: 'F8FAFC',
            color: '1E293B',
            align: h.align,
            fontSize: 18,
          })
        ),
      }),
      ...summarySubjects.map(
        (subj, idx) =>
          new TableRow({
            children: [
              makeDocCell(`${subj.code} - ${subj.name} (${subj.credits} Cr)`, {
                bold: true,
                fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                fontSize: 18,
              }),
              ...SUBJECT_MATRIX_GRADES.map((g) =>
                makeDocCell(String(subj.matrixCounts[g] ?? 0), {
                  align: AlignmentType.CENTER,
                  fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                  color: g === 'F' && subj.matrixCounts.F > 0 ? 'B91C1C' : '111827',
                  fontSize: 18,
                })
              ),
              makeDocCell(`${subj.passPctOfAppeared}%`, {
                bold: true,
                align: AlignmentType.RIGHT,
                fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                color: subj.passPctOfAppeared >= 85 ? '047857' : subj.passPctOfAppeared < 60 ? 'B91C1C' : '111827',
                fontSize: 18,
              }),
            ],
          })
      ),
    ],
  });

  // Page 2+: Editable Student-Wise Marks Record
  const stuHeaderRow = new TableRow({
    tableHeader: true,
    children: [
      makeDocCell('Sl', { bold: true, fill: 'F8FAFC', align: AlignmentType.CENTER, fontSize: 16 }),
      makeDocCell('USN', { bold: true, fill: 'F8FAFC', fontSize: 16 }),
      makeDocCell('Student Name', { bold: true, fill: 'F8FAFC', fontSize: 16 }),
      ...activeSubjects.map((s) =>
        makeDocCell(s.code, { bold: true, fill: 'F8FAFC', align: AlignmentType.CENTER, fontSize: 16 })
      ),
      makeDocCell('Reg Cr', { bold: true, fill: 'F8FAFC', align: AlignmentType.RIGHT, fontSize: 16 }),
      makeDocCell('Acq Cr', { bold: true, fill: 'F8FAFC', align: AlignmentType.RIGHT, fontSize: 16 }),
      makeDocCell('SGPA', { bold: true, fill: 'F8FAFC', align: AlignmentType.RIGHT, fontSize: 16 }),
      makeDocCell('Status', { bold: true, fill: 'F8FAFC', fontSize: 16 }),
    ],
  });

  const stuBodyRows = tableStudents.map(
    (stu, idx) =>
      new TableRow({
        children: [
          makeDocCell(String(stu.slNo), {
            align: AlignmentType.CENTER,
            fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
            fontSize: 16,
          }),
          makeDocCell(stu.usn, {
            fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
            fontSize: 16,
          }),
          makeDocCell(stu.name, {
            fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
            fontSize: 16,
          }),
          ...activeSubjects.map((s) => {
            const c = stu.subjects[s.code];
            const txt = c.interpretation.outcome === 'absent' ? 'NA' : c.interpretation.label;
            return makeDocCell(txt, {
              align: AlignmentType.CENTER,
              fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
              color:
                c.interpretation.outcome === 'fail'
                  ? 'B91C1C'
                  : c.interpretation.outcome === 'ne'
                  ? 'B45309'
                  : c.interpretation.outcome === 'absent'
                  ? '9CA3AF'
                  : '111827',
              fontSize: 16,
            });
          }),
          makeDocCell(String(stu.creditsRequired), {
            align: AlignmentType.RIGHT,
            fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
            fontSize: 16,
          }),
          makeDocCell(String(stu.creditsEarned), {
            bold: true,
            align: AlignmentType.RIGHT,
            fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
            fontSize: 16,
          }),
          makeDocCell(stu.sgpa !== null ? stu.sgpa.toFixed(2) : '—', {
            bold: true,
            align: AlignmentType.RIGHT,
            fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
            fontSize: 16,
          }),
          makeDocCell(stu.overallStatus, {
            fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
            color:
              stu.overallStatus === 'All Clear' || stu.overallStatus === 'Audit Only'
                ? '047857'
                : stu.overallStatus === 'Has Backlogs (F)'
                ? 'B91C1C'
                : 'B45309',
            fontSize: 16,
          }),
        ],
      })
  );

  return new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              orientation: PageOrientation.LANDSCAPE,
            },
            margin: {
              top: 720,
              bottom: 720,
              left: 720,
              right: 720,
            },
          },
        },
        children: [
          new Paragraph({
            spacing: { after: 60 },
            children: [
              new TextRun({
                text: 'Semester Result Analysis',
                bold: true,
                size: 32,
                color: '0F172A',
                font: 'Calibri',
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 220 },
            children: [
              new TextRun({
                text: `${analysis.datasetName}   |   ${overview.totalStudents} Students   |   ${overview.standardSemCredits} Credits / Semester   |   ${new Date().toLocaleDateString()}`,
                size: 20,
                color: '475569',
                font: 'Calibri',
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 100 },
            children: [
              new TextRun({
                text: 'Overall Semester Pass Percentage',
                bold: true,
                size: 23,
                color: '0F172A',
                font: 'Calibri',
              }),
            ],
          }),
          passSummaryTable,
          new Paragraph({
            spacing: { before: 260, after: 100 },
            children: [
              new TextRun({
                text: 'Subject-Wise Grade Counts & Success Percentage',
                bold: true,
                size: 23,
                color: '0F172A',
                font: 'Calibri',
              }),
            ],
          }),
          subjectTable,
          new Paragraph({
            spacing: { before: 120, after: 0 },
            children: [
              new TextRun({
                text: 'Success % = Passed students (grades O through D) divided by Appeared students (Passed + F).',
                size: 17,
                color: '64748B',
                font: 'Calibri',
              }),
            ],
          }),
          new Paragraph({
            children: [new PageBreak()],
          }),
          new Paragraph({
            spacing: { after: 120 },
            children: [
              new TextRun({
                text: `Student-Wise Marks & Credit Record (${tableStudents.length} Students)`,
                bold: true,
                size: 24,
                color: '0F172A',
                font: 'Calibri',
              }),
            ],
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [stuHeaderRow, ...stuBodyRows],
          }),
        ],
      },
    ],
  });
}

export async function exportAnalysisWord(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
): Promise<void> {
  const doc = createAnalysisWordDocument(analysis, options);
  const blob = await Packer.toBlob(doc);
  const slug = analysis.datasetId.replace(/[^a-z0-9_-]/gi, '_');
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${slug}_result_analysis.docx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/* -------------------------------------------------------------------------- */
/* PDF Export                                                                 */
/* -------------------------------------------------------------------------- */

export function createAnalysisPdfDoc(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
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
  doc.text('Semester Grade & Credit Result Analysis', margin + 4, y + 7);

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

  y += 20;

  // --- Highlight #1: Overall Semester Pass % & KPIs ---
  const gap = 3.5;
  const kpiW = (contentW - gap * 3) / 4;
  const kpiH = 19;
  const kpis = [
    {
      label: 'Overall Semester Pass % (Credits)',
      val: `${overview.semesterCreditPassPct}%`,
      sub: `${overview.totalCreditsAcquired.toLocaleString()} / ${overview.totalCreditsRegistered.toLocaleString()} credits acquired`,
      accent: true,
    },
    {
      label: 'Full-Credit Students Pass %',
      val: `${overview.semesterStudentPassPct}% (${overview.fullPassStudentsCount}/${overview.registeredStudentsCount})`,
      sub: `${overview.regularCount} Regular · ${overview.lateralCount} Lateral · ${overview.backlogCount} Backlog`,
      accent: false,
    },
    {
      label: 'Semester Credits (Per Student)',
      val: `${overview.standardSemCredits} Cr  (Avg: ${overview.avgCreditsEarned})`,
      sub: `${overview.studentsRegisteredFullSem} full ${overview.maxCreditsPerStudent} Cr · ${overview.studentsWithZeroCredits} zero Cr`,
      accent: false,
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

  // --- Highlight #2: Subject-Wise 13-Column Grade & Success % Matrix ---
  const summarySubjects = includeAudit
    ? analysis.subjectSummaries
    : analysis.subjectSummaries.filter((s) => s.isCore);
  const oLabel = analysis.hasSGrades ? 'O(S)' : 'O';

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text('Subject-Wise Grade Distribution & Success % (13-Column Matrix)', margin, y + 3.5);

  autoTable(doc, {
    startY: y + 5.5,
    margin: { left: margin, right: margin },
    head: [['Subject', oLabel, 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'F', 'NE', 'NA', 'Success %']],
    body: summarySubjects.map((subj) => [
      `${subj.code} - ${subj.shortName} (${subj.credits} Cr)`,
      String(subj.matrixCounts.O),
      String(subj.matrixCounts['A+']),
      String(subj.matrixCounts.A),
      String(subj.matrixCounts['B+']),
      String(subj.matrixCounts.B),
      String(subj.matrixCounts['C+']),
      String(subj.matrixCounts.C),
      String(subj.matrixCounts.D),
      String(subj.matrixCounts.F),
      String(subj.matrixCounts.NE),
      String(subj.matrixCounts.NA),
      `${subj.passPctOfAppeared}% (${subj.passedCount}/${subj.appearedCount})`,
    ]),
    theme: 'grid',
    styles: {
      font: 'helvetica',
      fontSize: 7.2,
      cellPadding: 1.5,
      lineColor: [226, 232, 240],
      lineWidth: 0.15,
      textColor: [30, 41, 59],
      halign: 'center',
    },
    headStyles: {
      fillColor: [241, 245, 249],
      textColor: [15, 23, 42],
      fontStyle: 'bold',
    },
    columnStyles: {
      0: { cellWidth: 68, halign: 'left', fontStyle: 'bold' },
      12: { cellWidth: 28, halign: 'right', fontStyle: 'bold' },
    },
  });

  // Page 2: Additional Charts (Credits, Grade Bar Chart, SGPA Bands)
  doc.addPage('a4', 'landscape');
  doc.setFillColor(248, 250, 252);
  doc.rect(0, 0, pageW, pageH, 'F');

  let py2 = 12;
  const rowH = 74;
  const leftW = contentW * 0.42;
  const rightW = contentW - leftW - gap;
  const rightX = margin + leftW + gap;

  // Left: Student Credits Distribution
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(margin, py2, leftW, rowH, 1.5, 1.5, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text(
    `Student Credits Distribution (${creditViewMode === 'earned' ? 'Earned' : 'Required'})`,
    margin + 4,
    py2 + 6.5
  );

  const buckets = creditViewMode === 'earned' ? analysis.creditBuckets : analysis.requiredCreditBuckets;
  const maxBucket = Math.max(...buckets.map((b) => b.count), 1);
  let by = py2 + 15;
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
      doc.setFillColor(creditViewMode === 'earned' ? 37 : 51, creditViewMode === 'earned' ? 99 : 65, creditViewMode === 'earned' ? 235 : 85);
      doc.roundedRect(margin + 4, by + 1.5, Math.max(2, (b.count / maxBucket) * trackW), 2.5, 0.5, 0.5, 'F');
    }
    by += 9.5;
  });

  // Right: Grade Distribution Bar Chart
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(rightX, py2, rightW, rowH, 1.5, 1.5, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  const gradeScopeLabel = selectedGradeSubject === 'ALL_CORE' ? 'All Core Subjects' : selectedGradeSubject;
  doc.text(`Grade Distribution (${gradeScopeLabel})`, rightX + 4, py2 + 6.5);

  const gradeCounts =
    selectedGradeSubject === 'ALL_CORE'
      ? analysis.overallCoreGradeCounts
      : analysis.subjectSummaries.find((s) => s.code === selectedGradeSubject)?.gradeCounts ??
        analysis.overallCoreGradeCounts;
  const gradeTot = Object.values(gradeCounts).reduce((a, b) => a + b, 0);
  const gradeItems = SUBJECT_MATRIX_GRADES.map((sym) => ({
    sym,
    label: sym,
    count: gradeCounts[sym] ?? 0,
    pct: gradeTot > 0 ? Number((((gradeCounts[sym] ?? 0) / gradeTot) * 100).toFixed(1)) : 0,
  }));

  const maxGradeCnt = Math.max(...gradeItems.map((i) => i.count), 1);
  const baseLineY = py2 + rowH - 9;
  const maxBarH = rowH - 26;
  const slotW = (rightW - 10) / gradeItems.length;

  doc.setDrawColor(226, 232, 240);
  doc.line(rightX + 5, baseLineY, rightX + rightW - 5, baseLineY);

  gradeItems.forEach((item, idx) => {
    const cx = rightX + 5 + idx * slotW + slotW / 2;
    const barW = Math.min(10, slotW * 0.62);
    const barH = item.count > 0 ? Math.max(2, (item.count / maxGradeCnt) * maxBarH) : 0;
    const rgb = pdfGradeBarRgb(item.sym);
    if (barH > 0) {
      doc.setFillColor(rgb[0], rgb[1], rgb[2]);
      doc.roundedRect(cx - barW / 2, baseLineY - barH, barW, barH, 0.7, 0.7, 'F');
    }
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.6);
    doc.setTextColor(51, 65, 85);
    doc.text(String(item.count), cx, baseLineY - barH - 3.4, { align: 'center' });
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(5.8);
    doc.setTextColor(100, 116, 139);
    doc.text(`${item.pct}%`, cx, baseLineY - barH - 1.0, { align: 'center' });
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(15, 23, 42);
    doc.text(item.label, cx, baseLineY + 4.3, { align: 'center' });
  });

  // Grading Reference Strip
  py2 += rowH + 5;
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(226, 232, 240);
  doc.roundedRect(margin, py2, contentW, 10, 1.2, 1.2, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.5);
  doc.setTextColor(51, 65, 85);
  doc.text('Grading Reference:', margin + 4, py2 + 6.2);
  doc.setFont('helvetica', 'normal');
  doc.setTextColor(100, 116, 139);
  doc.text(
    'O/S = Outstanding (10) · A+ = Excellent (9) · A = Very Good (8) · B+ = Good (7) · B = Above Avg (6) · C+ = Avg (5.5) · C = Satisfactory (5) · D = Pass (4) · F = Fail · NE = Not Eligible · NA = Not Appeared',
    margin + 32,
    py2 + 6.2
  );

  // Page 3+: Student-Wise Marks & Credit Analyzation Table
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
    `${analysis.datasetName}  ·  Grade & Grade Points per subject (empty cells shown as NA)`,
    margin,
    16.5
  );

  const headRow = [
    'Sl',
    'Student',
    ...activeSubjects.map((s) => `${s.code}\n${s.shortName} (${s.credits}Cr)`),
    'Reg\nCr',
    'Acq\nCr',
    'SGPA',
    'CGPA',
    'Overall Result',
  ];

  const bodyRows = tableStudents.map((stu) => [
    String(stu.slNo),
    `${stu.name}\n${stu.usn}${stu.batchType !== 'Regular' ? ` · ${stu.batchType}` : ''}`,
    ...activeSubjects.map((s) => {
      const cell = stu.subjects[s.code];
      if (cell.interpretation.outcome === 'absent') return 'NA';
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
        if (rawText === 'NA') {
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
  options?: ResultExportOptions
): void {
  const doc = createAnalysisPdfDoc(analysis, options);
  const slug = analysis.datasetId.replace(/[^a-z0-9_-]/gi, '_');
  doc.save(`${slug}_result_analysis.pdf`);
}
