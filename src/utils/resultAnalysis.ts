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
import ExcelJS from 'exceljs';
import type { DatasetMetadata } from '../types/text2sql';

export type GradeOutcome = 'pass' | 'fail' | 'withheld' | 'withdrawn' | 'ne' | 'dx' | 'absent';

export const SUBJECT_MATRIX_GRADES = [
  'O',
  'A+',
  'A',
  'B+',
  'B',
  'C',
  'D',
  'E',
  'F',
  'P',
  'X',
  'W',
  'NE',
  'DX',
] as const;

export type SubjectMatrixGradeKey = (typeof SUBJECT_MATRIX_GRADES)[number];

export interface GradeInterpretation {
  symbol: string;
  matrixKey: SubjectMatrixGradeKey | null;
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
  batchKey: string;
  batchLabel: string;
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
  hasExplicitCredits: boolean;
  subjects: Record<string, StudentSubjectCell>;
  creditsRequired: number;
  creditsEarned: number;
  creditAttainmentPct: number | null;
  sgpa: number | null;
  cgpa: number | null;
  passedCount: number;
  failedCount: number;
  withheldCount: number;
  withdrawnCount: number;
  neCount: number;
  dxCount: number;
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
  batchKey: string;
  batchLabel: string;
  totalStudents: number;
  registeredCount: number;
  appearedCount: number;
  passedCount: number;
  failedCount: number;
  withheldCount: number;
  withdrawnCount: number;
  neCount: number;
  dxCount: number;
  absentCount: number;
  passPctOfRegistered: number;
  passPctOfAppeared: number;
  avgGradePoints: number | null;
  hasAuditPass: boolean;
  matrixCounts: Record<SubjectMatrixGradeKey, number>;
  gradeCounts: Record<string, number>;
}

export interface BatchAnalysisSummary {
  batchKey: string;
  batchLabel: string;
  isNumericBatch: boolean;
  subjectCount: number;
  coreSubjectCount: number;
  standardCredits: number;
  studentCount: number;
  totalCreditsRegistered: number;
  totalCreditsAcquired: number;
  semesterCreditPassPct: number;
  registeredStudentsCount: number;
  fullPassStudentsCount: number;
  semesterStudentPassPct: number;
  allClearCount: number;
  avgSgpa: number;
}

export interface DistributionBucket {
  label: string;
  count: number;
  pct: number;
}

export interface DatasetResultAnalysis {
  datasetId: string;
  datasetName: string;
  activeBatchKey?: string;
  activeBatchLabel?: string;
  isSupported: boolean;
  unsupportedReason?: string;
  hasSGrades: boolean;
  hasMultiSchemeBatches: boolean;
  subjects: SubjectDefinition[];
  students: AnalyzedStudentRow[];
  subjectSummaries: SubjectAnalysisSummary[];
  batchSummaries: BatchAnalysisSummary[];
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
  { symbol: 'O (or S)', meaning: 'Outstanding (NCP)', points: '10', outcome: 'pass' },
  { symbol: 'A+', meaning: 'Excellent (NCP)', points: '9', outcome: 'pass' },
  { symbol: 'A', meaning: 'Very Good (NCP)', points: '8', outcome: 'pass' },
  { symbol: 'B+', meaning: 'Good (NCP)', points: '7', outcome: 'pass' },
  { symbol: 'B', meaning: 'Above Average (NCP)', points: '6', outcome: 'pass' },
  { symbol: 'C', meaning: 'Satisfactory (NCP)', points: '5', outcome: 'pass' },
  { symbol: 'D', meaning: 'Marginally Satisfactory (NCP)', points: '4.5', outcome: 'pass' },
  { symbol: 'E', meaning: 'Minimum Pass (NCP)', points: '4', outcome: 'pass' },
  { symbol: 'F', meaning: 'Fail (Included in NCA, excluded from NCP)', points: '0', outcome: 'fail' },
  { symbol: 'P', meaning: 'Pass / Cleared Audit Course (NCP)', points: '0 Cr', outcome: 'pass' },
  { symbol: 'X', meaning: 'Result Withheld (Included in NCA)', points: '—', outcome: 'withheld' },
  { symbol: 'W', meaning: 'Withdrawn', points: '—', outcome: 'withdrawn' },
  { symbol: 'NE', meaning: 'Not Eligible', points: '—', outcome: 'ne' },
  { symbol: 'DX', meaning: 'Attendance Shortage / Dropped (DX)', points: '—', outcome: 'dx' },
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
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CS33',
    name: 'Discrete Mathematical Structures',
    shortName: 'Discrete Math',
    credits: 4,
    gradeCol: 'cs33_dms_grade',
    gpCol: 'cs33_dms_gp',
    isCore: true,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CS31',
    name: 'Engineering Mathematics-III',
    shortName: 'Engg. Math-III',
    credits: 4,
    gradeCol: 'cs31_math3_grade',
    gpCol: 'cs31_math3_gp',
    isCore: true,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CS34',
    name: 'Theory of Computation',
    shortName: 'Theory of Comp.',
    credits: 4,
    gradeCol: 'cs34_toc_grade',
    gpCol: 'cs34_toc_gp',
    isCore: true,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CS35',
    name: 'Analog and Digital Design',
    shortName: 'Analog & Digital',
    credits: 4,
    gradeCol: 'cs35_add_grade',
    gpCol: 'cs35_add_gp',
    isCore: true,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CS36',
    name: 'Object Oriented Programming',
    shortName: 'OOP',
    credits: 3,
    gradeCol: 'cs36_oop_grade',
    gpCol: 'cs36_oop_gp',
    isCore: true,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CSL37',
    name: 'Object Oriented Programming Lab',
    shortName: 'OOP Lab',
    credits: 1,
    gradeCol: 'csl37_oop_lab_grade',
    gpCol: 'csl37_oop_lab_gp',
    isCore: true,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CSL38',
    name: 'Data Structures Lab',
    shortName: 'DS Lab',
    credits: 1,
    gradeCol: 'csl38_ds_lab_grade',
    gpCol: 'csl38_ds_lab_gp',
    isCore: true,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'AM31',
    name: 'Additional Mathematics-I',
    shortName: 'Addl. Math-I',
    credits: 0,
    gradeCol: 'am31_add_math1_grade',
    isCore: false,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'MATDIP401',
    name: 'Advanced Mathematics-II',
    shortName: 'Adv. Math-II',
    credits: 0,
    gradeCol: 'matdip401_adv_math2_grade',
    isCore: false,
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
  },
  {
    code: 'CS33(O)',
    name: 'Discrete Math Structures (Old)',
    shortName: 'DMS (Old)',
    credits: 4,
    gradeCol: 'cs33_old_dms_grade',
    gpCol: 'cs33_old_dms_gp',
    isCore: false,
    batchKey: 'OLD',
    batchLabel: 'Old Syllabus',
  },
  {
    code: 'CS31(O)',
    name: 'Engg. Mathematics-III (Old)',
    shortName: 'Math-III (Old)',
    credits: 4,
    gradeCol: 'cs31_old_math3_grade',
    isCore: false,
    batchKey: 'OLD',
    batchLabel: 'Old Syllabus',
  },
];

const KNOWN_GRADE_TOKENS = new Set([
  'O', 'S', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'E', 'F', 'P', 'PP', 'PASS',
  'X', 'W', 'NE', 'DX', 'FAIL', 'FF', 'AB', 'ABS', 'ABSENT', 'NA', 'N/A', 'NOT APPEARED',
]);

const NON_SUBJECT_COLUMN_REGEX =
  /^(sl_no|sno|sr_no|serial_no|slno|usn|univ_seat_no|university_seat_no|university_seat_number|student_id|roll_no|reg_no|register_no|registration_no|hall_ticket|name|full_name|student_name|candidate_name|batch|section|sem|semester|branch|dept|department|gender|scholarship_status|result|overall_result|status|overall_status|remarks|ack_no|sgpa|cgpa|gpa|sem_gpa|semester_gpa|cuml_gpa|tgp_prev|tcre_prev|cuml_points|cuml_credits|cuml_reg_credits|cumulative_points|cumulative_credits|cumulative_reg_credits|credits_acquired.*|credits_registered.*|credits_earned.*|credits_required.*|crdt_acq.*|crdt_regd.*|registered_credits|acquired_credits|earned_credits|required_credits|total_credits.*|percentage|pct)$/i;

export function interpretGradeSymbol(raw: string | number | null | undefined): GradeInterpretation {
  if (raw === null || raw === undefined) {
    return {
      symbol: 'NA',
      matrixKey: null,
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
      matrixKey: null,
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
    case 'C':
      return { symbol: upper, matrixKey: 'C', label: upper, meaning: 'Satisfactory (C)', scalePoints10: 5, outcome: 'pass' };
    case 'D':
      return { symbol: 'D', matrixKey: 'D', label: 'D', meaning: 'Marginally Satisfactory (D)', scalePoints10: 4.5, outcome: 'pass' };
    case 'E':
      return { symbol: 'E', matrixKey: 'E', label: 'E', meaning: 'Minimum Pass (E)', scalePoints10: 4, outcome: 'pass' };
    case 'PASS':
    case 'P':
    case 'PP':
      return { symbol: upper === 'PASS' ? 'Pass' : upper, matrixKey: 'P', label: upper === 'PASS' ? 'Pass' : upper, meaning: 'Pass / Cleared', scalePoints10: null, outcome: 'pass' };
    case 'F':
    case 'FAIL':
    case 'FF':
      return { symbol: 'F', matrixKey: 'F', label: 'F', meaning: 'Fail', scalePoints10: 0, outcome: 'fail' };
    case 'X':
      return { symbol: 'X', matrixKey: 'X', label: 'X', meaning: 'Result Withheld', scalePoints10: null, outcome: 'withheld' };
    case 'W':
      return { symbol: 'W', matrixKey: 'W', label: 'W', meaning: 'Withdrawn', scalePoints10: null, outcome: 'withdrawn' };
    case 'NE':
      return { symbol: 'NE', matrixKey: 'NE', label: 'NE', meaning: 'Not Eligible', scalePoints10: null, outcome: 'ne' };
    case 'DX':
      return { symbol: 'DX', matrixKey: 'DX', label: 'DX', meaning: 'Attendance Shortage / Dropped (DX)', scalePoints10: null, outcome: 'dx' };
    case 'NA':
    case 'N/A':
    case 'NOT APPEARED':
    case 'AB':
    case 'ABS':
    case 'ABSENT':
      return {
        symbol: 'NA',
        matrixKey: null,
        label: 'NA',
        meaning: 'Not Appeared / Absent',
        scalePoints10: null,
        outcome: 'absent',
      };
    default:
      return { symbol: str, matrixKey: 'P', label: str, meaning: str, scalePoints10: null, outcome: 'pass' };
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

export function extractSubjectBatchInfo(code: string): {
  batchKey: string;
  batchLabel: string;
  isNumericBatch: boolean;
} {
  const clean = code.trim().toUpperCase().replace(/[\s-]+/g, '');
  const leadMatch = clean.match(/^(\d{2})[A-Z]{1,6}\d+/i);
  if (leadMatch) {
    return {
      batchKey: leadMatch[1],
      batchLabel: `${leadMatch[1]} Batch`,
      isNumericBatch: true,
    };
  }
  const letterLeadMatch = clean.match(/^[A-Z](\d{2})[A-Z]{1,6}\d+/i);
  if (letterLeadMatch) {
    return {
      batchKey: letterLeadMatch[1],
      batchLabel: `${letterLeadMatch[1]} Batch`,
      isNumericBatch: true,
    };
  }
  if (/\(O\)$/i.test(clean)) {
    return {
      batchKey: 'OLD',
      batchLabel: 'Old Syllabus',
      isNumericBatch: false,
    };
  }
  return {
    batchKey: 'COMMON',
    batchLabel: 'Current Scheme',
    isNumericBatch: false,
  };
}

function compareBatchKeys(a: string, b: string): number {
  const aNum = /^\d{2}$/.test(a);
  const bNum = /^\d{2}$/.test(b);
  if (aNum && bNum) return Number(b) - Number(a);
  if (aNum && !bNum) return -1;
  if (!aNum && bNum) return 1;
  if (a === 'COMMON' && b === 'OLD') return -1;
  if (a === 'OLD' && b === 'COMMON') return 1;
  return a.localeCompare(b);
}

function parseSubjectCodeAndName(colName: string, originalName: string): { code: string; name: string; shortName: string } {
  // Strip credit tags FIRST so trailing words like "Grade" in "24CS41 Grade [4 Cr]" are cleanly stripped next
  const cleanOrig = originalName
    .replace(/(?:\(|\[)\s*\d+\s*cr(?:edits?)?\s*(?:\)|\])/gi, ' ')
    .replace(/[_\s\-]+(grade|gr|grd)$/i, '')
    .replace(/\s+/g, ' ')
    .trim();

  // 1. Try matching leading course code in originalName (allows optional single space/hyphen e.g. 24CS 41, 24CS-41, CS33(O))
  const origCodeMatch = cleanOrig.match(
    /^((?:\d{2}|[a-z]\d{2})?[a-z]{1,6}\s*-?\s*\d{2,4}[a-z0-9]*(?:\([a-z0-9]+\))?)(?:[\s_\-:]+(.+))?$/i
  );
  if (origCodeMatch) {
    const code = origCodeMatch[1].toUpperCase().replace(/[\s-]+/g, '');
    const restRaw = origCodeMatch[2]
      ? toTitleCase(origCodeMatch[2].replace(/_/g, ' ').replace(/^[-\s:]+/, '').trim())
      : code;
    const finalName = restRaw && !/^(grade|gr|grd)$/i.test(restRaw) ? restRaw : code;
    const shortName = finalName.length > 20 ? finalName.slice(0, 19).trim() + '…' : finalName;
    return { code, name: finalName, shortName };
  }

  // 2. Search anywhere inside originalName for embedded course code like "Discrete Math (24CS33)" or "Data Structures - 20CS32"
  const inlineCodeMatch =
    cleanOrig.match(/\b((?:\d{2}|[a-z]\d{2})[a-z]{1,6}\s*-?\s*\d{2,4}[a-z0-9]*(?:\([a-z0-9]+\))?)\b/i) ??
    cleanOrig.match(/\b([a-z]{2,6}\d{2,4}[a-z0-9]*(?:\([a-z0-9]+\))?)\b/i);
  if (inlineCodeMatch && inlineCodeMatch.index !== undefined) {
    const matchedRaw = inlineCodeMatch[1];
    const code = matchedRaw.toUpperCase().replace(/[\s-]+/g, '');
    const strippedTitle = (
      cleanOrig.slice(0, inlineCodeMatch.index) +
      ' ' +
      cleanOrig.slice(inlineCodeMatch.index + matchedRaw.length)
    )
      .replace(/[()[\]]/g, ' ')
      .replace(/\s+[-–—:]\s+/g, ' ')
      .replace(/^[\s\-–—:]+|[\s\-–—:]+$/g, '')
      .replace(/\s+/g, ' ')
      .trim();
    const name = strippedTitle ? toTitleCase(strippedTitle.replace(/_/g, ' ')) : code;
    const shortName = name.length > 20 ? name.slice(0, 19).trim() + '…' : name;
    return { code, name, shortName };
  }

  const base = colName
    .replace(/_(grade|gr|grd)$/i, '')
    .replace(/_\d+_cr$/i, '')
    .replace(/^col_/, '');

  // 3. Fallback: Match course code prefix in sanitized column name
  const codeMatch = base.match(/^((?:\d{2}|[a-z]\d{2})?[a-z]{1,6}\d{2,4}[a-z0-9]*)(?:_(.+))?$/i);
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

  // 4. Last-resort inline code search in sanitized column name (e.g. discrete_math_24cs33)
  const colInlineMatch = base.match(/(?:^|_)((?:\d{2}|[a-z]\d{2})[a-z]{1,6}\d{2,4}[a-z0-9]*)(?:_|$)/i);
  if (colInlineMatch) {
    const code = colInlineMatch[1].toUpperCase();
    const strippedCol = base
      .replace(new RegExp(`(?:^|_)${colInlineMatch[1]}(?:_|$)`, 'i'), '_')
      .replace(/^_+|_+$/g, '')
      .replace(/_/g, ' ')
      .trim();
    const name = strippedCol ? toTitleCase(strippedCol) : code;
    const shortName = name.length > 20 ? name.slice(0, 19).trim() + '…' : name;
    return { code, name, shortName };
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
  nonNullCount: number,
  allowSparseNumericBatch: boolean
): { credits: number; isCore: boolean } {
  const batchInfo = extractSubjectBatchInfo(code);
  const sparseRatio = rows.length > 0 ? nonNullCount / rows.length : 1;
  const isSparseHidden =
    /\(O\)$/i.test(code) ||
    (!allowSparseNumericBatch && !batchInfo.isNumericBatch && rows.length >= 10 && sparseRatio < 0.2);

  // 1. Explicit credit number inside original header like "CS42 (4)" or "CS42 [3 Cr]"
  const headerCrMatch = originalName.match(/(?:\(|\[)\s*(\d)\s*(?:cr(?:edits?)?)?\s*(?:\)|\])/i);
  if (headerCrMatch) {
    const cr = Number(headerCrMatch[1]);
    return { credits: cr, isCore: cr > 0 && !isSparseHidden };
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
      return { credits: bestCredit, isCore: !isSparseHidden };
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
  const isExplicitAuditCode = /^(?:\d{2})?(?:MATDIP|AM\d+|DIP|AUDIT|NCMC|BNSK|BYOK|BPEK|UHV|NSS|YOGA)/i.test(code);
  if (isExplicitAuditCode || (!batchInfo.isNumericBatch && passOnlyCount > 0 && letterGradeCount === 0)) {
    return { credits: 0, isCore: false };
  }

  // 4. Lab / Project / Theory heuristic default
  if (/L\d+[A-Z]?$/i.test(code) || /\blab\b/i.test(originalName)) {
    return { credits: 1, isCore: !isSparseHidden };
  }
  return { credits: 4, isCore: !isSparseHidden };
}

function detectSubjectsFromDataset(
  dataset: DatasetMetadata,
  rows: Array<Record<string, string | number | null>>
): SubjectDefinition[] {
  const colNames = new Set(dataset.columns.map((c) => c.name));
  if (dataset.id === 'msrit_cse_sem3_results_2022' || colNames.has('cs32_data_structures_grade')) {
    return MSRIT_SEM3_SUBJECTS.filter((s) => colNames.has(s.gradeCol));
  }

  const rawCandidates: Array<{
    colIdx: number;
    colName: string;
    originalName: string;
    base: string;
    baseWithoutCr: string;
    code: string;
    name: string;
    shortName: string;
    nonNullCount: number;
    batchKey: string;
    batchLabel: string;
    isNumericBatch: boolean;
  }> = [];
  const usedCodes = new Set<string>();

  for (let colIdx = 0; colIdx < dataset.columns.length; colIdx++) {
    const col = dataset.columns[colIdx];
    if (col.type !== 'TEXT' || NON_SUBJECT_COLUMN_REGEX.test(col.name)) continue;
    const lower = col.name.toLowerCase();

    const matchesHeaderPattern =
      /_(grade|gr|grd)$/i.test(lower) ||
      /^(sub|subject|course)_?\d*/i.test(lower) ||
      /^(?:col_)?(?:\d{2}|[a-z]\d{2})?[a-z]{1,6}\d{2,4}[a-z0-9]*(?:_|$)/i.test(lower);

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
    const baseWithoutCr = base.replace(/_\d+_cr$/i, '');
    const parsed = parseSubjectCodeAndName(col.name, col.originalName);
    let code = parsed.code;
    if (usedCodes.has(code)) {
      code = `${code}_${rawCandidates.length + 1}`;
    }
    usedCodes.add(code);
    const batchInfo = extractSubjectBatchInfo(code);

    rawCandidates.push({
      colIdx,
      colName: col.name,
      originalName: col.originalName,
      base,
      baseWithoutCr,
      code,
      name: parsed.name,
      shortName: parsed.shortName,
      nonNullCount,
      batchKey: batchInfo.batchKey,
      batchLabel: batchInfo.batchLabel,
      isNumericBatch: batchInfo.isNumericBatch,
    });
  }

  const hasNumericBatches = rawCandidates.some((c) => c.isNumericBatch);

  return rawCandidates.map((cand) => {
    const nextCol = dataset.columns[cand.colIdx + 1];
    const gpCandidate =
      dataset.columns.find(
        (c) =>
          (c.type === 'INTEGER' || c.type === 'REAL') &&
          (c.name.toLowerCase() === `${cand.base}_gp` ||
            c.name.toLowerCase() === `${cand.baseWithoutCr}_gp` ||
            c.name.toLowerCase() === `${cand.base}_grade_points` ||
            c.name.toLowerCase() === `${cand.baseWithoutCr}_grade_points` ||
            c.name.toLowerCase() === `${cand.base}_pts` ||
            c.name.toLowerCase() === `${cand.base}_points` ||
            c.name.toLowerCase() === `${cand.code.toLowerCase()}_gp`)
      ) ??
      (nextCol &&
      (nextCol.type === 'INTEGER' || nextCol.type === 'REAL') &&
      (/^(gp|grade_points?|pts|points?)(_\d+)?$/i.test(nextCol.name) ||
        nextCol.name.toLowerCase().endsWith('_gp'))
        ? nextCol
        : undefined);

    const { credits, isCore } = inferSubjectCreditsFromRows(
      rows,
      cand.colName,
      gpCandidate?.name,
      cand.code,
      cand.originalName,
      cand.nonNullCount,
      hasNumericBatches
    );

    const normalizedBatchLabel =
      hasNumericBatches && cand.batchKey === 'COMMON' ? 'Common / Non-Prefixed' : cand.batchLabel;

    return {
      code: cand.code,
      name: cand.name,
      shortName: cand.shortName,
      credits,
      gradeCol: cand.colName,
      gpCol: gpCandidate?.name,
      isCore,
      batchKey: cand.batchKey,
      batchLabel: normalizedBatchLabel,
    };
  });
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
    C: 0,
    D: 0,
    E: 0,
    F: 0,
    P: 0,
    X: 0,
    W: 0,
    NE: 0,
    DX: 0,
  };
}

function scopeStudentsToBatch(
  allSubjects: SubjectDefinition[],
  batchSubjects: SubjectDefinition[],
  students: AnalyzedStudentRow[],
  batchKey: string
): AnalyzedStudentRow[] {
  const batchCodeSet = new Set(batchSubjects.map((s) => s.code));
  const outsideSubjects = allSubjects.filter((s) => !batchCodeSet.has(s.code));

  const scoped: AnalyzedStudentRow[] = [];
  for (const stu of students) {
    const enrolledInBatch = batchSubjects.some((s) => {
      const cell = stu.subjects[s.code];
      return cell && cell.interpretation.outcome !== 'absent';
    });
    if (!enrolledInBatch) continue;

    const hasOutsideNonAbsent = outsideSubjects.some((s) => {
      const cell = stu.subjects[s.code];
      return cell && cell.interpretation.outcome !== 'absent';
    });

    const filteredSubjects: Record<string, StudentSubjectCell> = {};
    let passedCount = 0;
    let failedCount = 0;
    let withheldCount = 0;
    let withdrawnCount = 0;
    let neCount = 0;
    let dxCount = 0;
    let absentCount = 0;
    let appearedCount = 0;

    for (const subj of batchSubjects) {
      const cell = stu.subjects[subj.code];
      filteredSubjects[subj.code] = cell;
      if (subj.isCore || subj.batchKey === batchKey) {
        const outcome = cell.interpretation.outcome;
        if (outcome === 'pass') {
          passedCount++;
          appearedCount++;
        } else if (outcome === 'fail') {
          failedCount++;
          appearedCount++;
        } else if (outcome === 'withheld') {
          withheldCount++;
          appearedCount++;
        } else if (outcome === 'withdrawn') {
          withdrawnCount++;
        } else if (outcome === 'ne') {
          neCount++;
        } else if (outcome === 'dx') {
          dxCount++;
        } else {
          absentCount++;
        }
      }
    }

    const useExplicitRowTotals = stu.hasExplicitCredits && !hasOutsideNonAbsent;
    const creditsRequired = useExplicitRowTotals
      ? stu.creditsRequired
      : batchSubjects.reduce((sum, s) => {
          const outcome = stu.subjects[s.code]?.interpretation.outcome ?? 'absent';
          return sum + (outcome !== 'absent' && outcome !== 'withdrawn' ? s.credits : 0);
        }, 0);
    const creditsEarned = useExplicitRowTotals
      ? stu.creditsEarned
      : batchSubjects.reduce((sum, s) => {
          const outcome = stu.subjects[s.code]?.interpretation.outcome ?? 'absent';
          return sum + (outcome === 'pass' ? s.credits : 0);
        }, 0);

    const creditAttainmentPct =
      creditsRequired > 0 ? Number(((creditsEarned / creditsRequired) * 100).toFixed(2)) : null;

    let sgpa = useExplicitRowTotals ? stu.sgpa : null;
    if (sgpa === null && creditsRequired > 0) {
      let weightedSum = 0;
      let hasScalePoints = false;
      for (const s of batchSubjects) {
        if (s.credits <= 0) continue;
        const cell = stu.subjects[s.code];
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

    let overallStatus: AnalyzedStudentRow['overallStatus'] = 'All Clear';
    if (creditsRequired === 0) {
      overallStatus = 'Audit Only';
    } else if (failedCount > 0) {
      overallStatus = 'Has Backlogs (F)';
    } else if (neCount > 0 || dxCount > 0 || withheldCount > 0 || creditsEarned < creditsRequired) {
      overallStatus = 'Not Eligible (NE)';
    }

    const overallStanding = classifyStanding(
      sgpa,
      creditsRequired,
      creditsEarned,
      failedCount,
      neCount + dxCount
    );

    scoped.push({
      ...stu,
      subjects: filteredSubjects,
      creditsRequired,
      creditsEarned,
      creditAttainmentPct,
      sgpa,
      passedCount,
      failedCount,
      withheldCount,
      withdrawnCount,
      neCount,
      dxCount,
      absentCount,
      appearedCount,
      overallStatus,
      overallStanding,
    });
  }

  return scoped;
}

function buildMetricsAnalysis(params: {
  datasetId: string;
  datasetName: string;
  activeBatchKey?: string;
  activeBatchLabel?: string;
  hasSGrades: boolean;
  hasMultiSchemeBatches: boolean;
  subjects: SubjectDefinition[];
  students: AnalyzedStudentRow[];
  allSubjectsForBatching?: SubjectDefinition[];
  allStudentsForBatching?: AnalyzedStudentRow[];
  existingBatchSummaries?: BatchAnalysisSummary[];
}): DatasetResultAnalysis {
  const {
    datasetId,
    datasetName,
    activeBatchKey,
    activeBatchLabel,
    hasSGrades,
    hasMultiSchemeBatches,
    subjects,
    students,
    allSubjectsForBatching,
    allStudentsForBatching,
    existingBatchSummaries,
  } = params;

  const coreSubjects = subjects.filter((s) => s.isCore);
  const activeGradeOrder: SubjectMatrixGradeKey[] = [...SUBJECT_MATRIX_GRADES];
  const overallCoreGradeCounts: Record<string, number> = initMatrixCounts();

  const subjectSummaries: SubjectAnalysisSummary[] = subjects.map((subj) => {
    let passedCount = 0; // NCP: O, A+, A, B+, B, C, D, E, P
    let failedCount = 0; // F
    let withheldCount = 0; // X
    let withdrawnCount = 0; // W
    let neCount = 0; // NE
    let dxCount = 0; // DX
    let absentCount = 0; // Empty / NA
    let gpSum = 0;
    let gpCount = 0;
    let hasAuditPass = false;
    const matrixCounts = initMatrixCounts();
    const gradeCounts: Record<string, number> = { ...initMatrixCounts(), Pass: 0 };

    for (const stu of students) {
      const cell = stu.subjects[subj.code];
      if (!cell) {
        absentCount++;
        continue;
      }
      const mKey = cell.interpretation.matrixKey;
      if (mKey) {
        matrixCounts[mKey] = (matrixCounts[mKey] ?? 0) + 1;
        gradeCounts[mKey] = (gradeCounts[mKey] ?? 0) + 1;
        if (subj.isCore) {
          overallCoreGradeCounts[mKey] = (overallCoreGradeCounts[mKey] ?? 0) + 1;
        }
      }
      if (mKey === 'P') {
        hasAuditPass = true;
        gradeCounts.Pass = (gradeCounts.Pass ?? 0) + 1;
      }

      if (cell.interpretation.outcome === 'pass') passedCount++;
      else if (cell.interpretation.outcome === 'fail') failedCount++;
      else if (cell.interpretation.outcome === 'withheld') withheldCount++;
      else if (cell.interpretation.outcome === 'withdrawn') withdrawnCount++;
      else if (cell.interpretation.outcome === 'ne') neCount++;
      else if (cell.interpretation.outcome === 'dx') dxCount++;
      else absentCount++;

      if (cell.gradePoints !== null) {
        gpSum += cell.gradePoints;
        gpCount++;
      }
    }

    const totalStudents = students.length;
    const registeredCount = totalStudents - absentCount - withdrawnCount;
    // NCA = Appeared candidates (NCP + F + X); Pass % = NCP / NCA * 100
    const appearedCount = passedCount + failedCount + withheldCount;
    const passPctOfRegistered =
      registeredCount > 0 ? Number(((passedCount / registeredCount) * 100).toFixed(2)) : 0;
    const passPctOfAppeared =
      appearedCount > 0 ? Number(((passedCount / appearedCount) * 100).toFixed(2)) : 0;
    const avgGradePoints = gpCount > 0 ? Number((gpSum / gpCount).toFixed(2)) : null;

    return {
      code: subj.code,
      name: subj.name,
      shortName: subj.shortName,
      credits: subj.credits,
      isCore: subj.isCore,
      batchKey: subj.batchKey,
      batchLabel: subj.batchLabel,
      totalStudents,
      registeredCount,
      appearedCount,
      passedCount,
      failedCount,
      withheldCount,
      withdrawnCount,
      neCount,
      dxCount,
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
  // Use mode registered credits when multiple numeric scheme batches exist in combined view so standardSemCredits stays per-batch
  const standardSemCredits =
    hasMultiSchemeBatches && !activeBatchKey && modeRequiredCredits > 0
      ? modeRequiredCredits
      : coreCreditSum > 0
      ? coreCreditSum
      : modeRequiredCredits;

  const totalCreditsRegistered = students.reduce((s, st) => s + st.creditsRequired, 0);
  const totalCreditsAcquired = students.reduce((s, st) => s + st.creditsEarned, 0);
  const avgCreditsRequired =
    totalStudents > 0 ? Number((totalCreditsRegistered / totalStudents).toFixed(2)) : 0;
  const avgCreditsEarned =
    totalStudents > 0 ? Number((totalCreditsAcquired / totalStudents).toFixed(2)) : 0;
  const semesterCreditPassPct =
    totalCreditsRegistered > 0
      ? Number(((totalCreditsAcquired / totalCreditsRegistered) * 100).toFixed(2))
      : 0;

  const registeredStudentsCount = students.filter((s) => s.creditsRequired > 0).length;
  const fullPassStudentsCount = students.filter(
    (s) => s.creditsRequired > 0 && s.creditsEarned >= s.creditsRequired
  ).length;
  const semesterStudentPassPct =
    registeredStudentsCount > 0
      ? Number(((fullPassStudentsCount / registeredStudentsCount) * 100).toFixed(2))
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

  let batchSummaries = existingBatchSummaries ?? [];
  if (!existingBatchSummaries && allSubjectsForBatching && allStudentsForBatching) {
    const batchGroups = new Map<string, { label: string; subjects: SubjectDefinition[] }>();
    for (const s of allSubjectsForBatching) {
      const existing = batchGroups.get(s.batchKey);
      if (existing) existing.subjects.push(s);
      else batchGroups.set(s.batchKey, { label: s.batchLabel, subjects: [s] });
    }
    const sortedKeys = Array.from(batchGroups.keys()).sort(compareBatchKeys);
    batchSummaries = sortedKeys
      .map((bKey) => {
        const grp = batchGroups.get(bKey)!;
        const scopedStudents = scopeStudentsToBatch(
          allSubjectsForBatching,
          grp.subjects,
          allStudentsForBatching,
          bKey
        );
        const regCr = scopedStudents.reduce((acc, st) => acc + st.creditsRequired, 0);
        const acqCr = scopedStudents.reduce((acc, st) => acc + st.creditsEarned, 0);
        const regStu = scopedStudents.filter((st) => st.creditsRequired > 0).length;
        const fullPassStu = scopedStudents.filter(
          (st) => st.creditsRequired > 0 && st.creditsEarned >= st.creditsRequired
        ).length;
        const batchCoreCr = grp.subjects.filter((s) => s.isCore).reduce((sum, s) => sum + s.credits, 0);
        const sgpas = scopedStudents.map((st) => st.sgpa).filter((v): v is number => v !== null);
        return {
          batchKey: bKey,
          batchLabel: grp.label,
          isNumericBatch: /^\d{2}$/.test(bKey),
          subjectCount: grp.subjects.length,
          coreSubjectCount: grp.subjects.filter((s) => s.isCore).length,
          standardCredits:
            batchCoreCr > 0
              ? batchCoreCr
              : grp.subjects.reduce((sum, s) => sum + s.credits, 0),
          studentCount: scopedStudents.length,
          totalCreditsRegistered: regCr,
          totalCreditsAcquired: acqCr,
          semesterCreditPassPct:
            regCr > 0 ? Number(((acqCr / regCr) * 100).toFixed(2)) : 0,
          registeredStudentsCount: regStu,
          fullPassStudentsCount: fullPassStu,
          semesterStudentPassPct:
            regStu > 0 ? Number(((fullPassStu / regStu) * 100).toFixed(2)) : 0,
          allClearCount: scopedStudents.filter((st) => st.overallStatus === 'All Clear').length,
          avgSgpa:
            sgpas.length > 0
              ? Number((sgpas.reduce((a, b) => a + b, 0) / sgpas.length).toFixed(2))
              : 0,
        };
      })
      .filter((b) => b.studentCount > 0 || b.coreSubjectCount > 0);
  }

  return {
    datasetId,
    datasetName,
    activeBatchKey,
    activeBatchLabel,
    isSupported: true,
    hasSGrades,
    hasMultiSchemeBatches,
    subjects,
    students,
    subjectSummaries,
    batchSummaries,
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
        totalStudents > 0 ? Number(((studentsWithFullCredits / totalStudents) * 100).toFixed(2)) : 0,
      studentsWithMaxSemCredits,
      maxCreditsPerStudent,
      studentsWithZeroCredits,
      allClearCount,
      allClearPct: totalStudents > 0 ? Number(((allClearCount / totalStudents) * 100).toFixed(2)) : 0,
      studentsWithFCount,
      studentsWithNeCount,
      avgSgpa,
      avgCgpa,
      highestSgpa: sgpaValues.length > 0 ? Math.max(...sgpaValues) : 0,
      highestCgpa: cgpaValues.length > 0 ? Math.max(...cgpaValues) : 0,
    },
  };
}

export function createBatchScopedAnalysis(
  analysis: DatasetResultAnalysis,
  batchKey: string
): DatasetResultAnalysis {
  if (!analysis.isSupported || !batchKey || batchKey === 'ALL') return analysis;
  const batchSubjects = analysis.subjects.filter((s) => s.batchKey === batchKey);
  if (batchSubjects.length === 0) return analysis;

  const batchMeta = analysis.batchSummaries.find((b) => b.batchKey === batchKey);
  const scopedStudents = scopeStudentsToBatch(
    analysis.subjects,
    batchSubjects,
    analysis.students,
    batchKey
  );

  return buildMetricsAnalysis({
    datasetId: analysis.datasetId,
    datasetName: analysis.datasetName,
    activeBatchKey: batchKey,
    activeBatchLabel: batchMeta?.batchLabel ?? batchSubjects[0].batchLabel,
    hasSGrades: analysis.hasSGrades,
    hasMultiSchemeBatches: analysis.hasMultiSchemeBatches,
    subjects: batchSubjects,
    students: scopedStudents,
    existingBatchSummaries: analysis.batchSummaries,
  });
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
        'This dataset does not contain subject-wise grade columns. Select "MSRIT CSE Sem-3 Grade Report (2022)" or upload any MSRIT semester result CSV/Excel/PDF sheet.',
      hasSGrades: false,
      hasMultiSchemeBatches: false,
      subjects: [],
      students: [],
      subjectSummaries: [],
      batchSummaries: [],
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

  let hasSGrades = false;
  const uniqueBatchKeys = new Set(subjects.map((s) => s.batchKey));
  const numericBatchCount = Array.from(uniqueBatchKeys).filter((k) => /^\d{2}$/.test(k)).length;
  const hasMultiSchemeBatches = numericBatchCount > 1 || (numericBatchCount >= 1 && uniqueBatchKeys.size > 1);

  // Sort subjects by batch order (numeric descending: 24 Batch, 22 Batch, 20 Batch, COMMON, OLD) while keeping original column order within each batch
  const orderedSubjects = [...subjects].sort((a, b) => compareBatchKeys(a.batchKey, b.batchKey));

  // Detect regular admission year prefix dynamically for student USN batch classification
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
    let withheldCount = 0;
    let withdrawnCount = 0;
    let neCount = 0;
    let dxCount = 0;
    let absentCount = 0;
    let appearedCount = 0;

    for (const subj of orderedSubjects) {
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
        } else if (interp.outcome === 'withheld') {
          withheldCount++;
          appearedCount++;
        } else if (interp.outcome === 'withdrawn') {
          withdrawnCount++;
        } else if (interp.outcome === 'ne') {
          neCount++;
        } else if (interp.outcome === 'dx') {
          dxCount++;
        } else {
          absentCount++;
        }
      }
    }

    const explicitReq = reqCreditsCol ? toNum(row[reqCreditsCol]) : null;
    const explicitAcq = earnedCreditsCol ? toNum(row[earnedCreditsCol]) : null;
    const hasExplicitCredits = explicitReq !== null && explicitAcq !== null;

    const creditsRequired =
      explicitReq ??
      orderedSubjects.reduce(
        (sum, s) =>
          sum +
          (subjectCells[s.code].interpretation.outcome !== 'absent' &&
          subjectCells[s.code].interpretation.outcome !== 'withdrawn'
            ? s.credits
            : 0),
        0
      );
    const creditsEarned =
      explicitAcq ??
      orderedSubjects.reduce(
        (sum, s) => sum + (subjectCells[s.code].interpretation.outcome === 'pass' ? s.credits : 0),
        0
      );

    const creditAttainmentPct =
      creditsRequired > 0 ? Number(((creditsEarned / creditsRequired) * 100).toFixed(2)) : null;

    // Fallback SGPA calculation from subjects if dataset has no explicit SGPA column
    let sgpa = sgpaCol ? toNum(row[sgpaCol]) : null;
    if (sgpa === null && creditsRequired > 0) {
      let weightedSum = 0;
      let hasScalePoints = false;
      for (const s of orderedSubjects) {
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
    } else if (neCount > 0 || dxCount > 0 || withheldCount > 0 || creditsEarned < creditsRequired) {
      overallStatus = 'Not Eligible (NE)';
    }

    const overallStanding = classifyStanding(sgpa, creditsRequired, creditsEarned, failedCount, neCount + dxCount);

    return {
      slNo,
      usn,
      name,
      batchType,
      hasExplicitCredits,
      subjects: subjectCells,
      creditsRequired,
      creditsEarned,
      creditAttainmentPct,
      sgpa,
      cgpa,
      passedCount,
      failedCount,
      withheldCount,
      withdrawnCount,
      neCount,
      dxCount,
      absentCount,
      appearedCount,
      overallStatus,
      overallStanding,
    };
  });

  return buildMetricsAnalysis({
    datasetId: dataset.id,
    datasetName: dataset.name,
    hasSGrades,
    hasMultiSchemeBatches,
    subjects: orderedSubjects,
    students,
    allSubjectsForBatching: orderedSubjects,
    allStudentsForBatching: students,
  });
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
    case 'C':
      return [2, 132, 199];
    case 'D':
    case 'E':
      return [99, 102, 241];
    case 'P':
      return [22, 163, 74];
    case 'F':
      return [225, 29, 72];
    case 'X':
      return [147, 51, 234];
    case 'W':
      return [100, 116, 139];
    case 'NE':
      return [245, 158, 11];
    case 'DX':
      return [234, 88, 12];
    default:
      return [203, 213, 225];
  }
}

export interface ResultExportOptions {
  includeAuditSubjects?: boolean;
  creditViewMode?: 'earned' | 'required';
  selectedGradeSubject?: string;
  studentsToExport?: AnalyzedStudentRow[];
  subjectSortByPass?: 'code' | 'pass_asc' | 'pass_desc';
}

function getOrderedSummarySubjects(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
): SubjectAnalysisSummary[] {
  const includeAudit = options?.includeAuditSubjects ?? false;
  const base = includeAudit
    ? analysis.subjectSummaries
    : analysis.subjectSummaries.filter((s) => s.isCore);
  const sortMode = options?.subjectSortByPass ?? 'code';
  if (sortMode === 'pass_desc') {
    return [...base].sort((a, b) => b.passPctOfAppeared - a.passPctOfAppeared);
  }
  if (sortMode === 'pass_asc') {
    return [...base].sort((a, b) => a.passPctOfAppeared - b.passPctOfAppeared);
  }
  return base;
}

/* -------------------------------------------------------------------------- */
/* Excel (.xlsx) Export via ExcelJS (Centered, Bordered, Batch-Wise Parity)   */
/* -------------------------------------------------------------------------- */

const EXCEL_THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  right: { style: 'thin', color: { argb: 'FFD1D5DB' } },
};

function styleExcelCell(
  cell: ExcelJS.Cell,
  opts: {
    bold?: boolean;
    size?: number;
    color?: string;
    fill?: string;
    align?: 'left' | 'center' | 'right';
    wrapText?: boolean;
    border?: boolean;
  }
): void {
  cell.font = {
    name: 'Calibri',
    size: opts.size ?? 10,
    bold: opts.bold ?? false,
    color: { argb: opts.color ?? 'FF0F172A' },
  };
  if (opts.fill) {
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: opts.fill },
    };
  }
  cell.alignment = {
    horizontal: opts.align ?? 'left',
    vertical: 'middle',
    wrapText: opts.wrapText ?? false,
  };
  if (opts.border !== false) {
    cell.border = EXCEL_THIN_BORDER;
  }
}

function appendSubjectMatrixBlockToSheet(
  ws: ExcelJS.Worksheet,
  oHeader: string,
  subjects: SubjectAnalysisSummary[]
): void {
  const headers = [
    'Subject',
    oHeader,
    'A+',
    'A',
    'B+',
    'B',
    'C',
    'D',
    'E',
    'F',
    'P',
    'X',
    'W',
    'NE',
    'DX',
    'NCP',
    'NCA',
    'Pass %',
  ];
  const headerRow = ws.addRow(headers);
  headerRow.height = 22;
  for (let c = 1; c <= 18; c++) {
    const cell = headerRow.getCell(c);
    const colColor =
      c === 10
        ? 'FFB91C1C'
        : c === 12
        ? 'FF7E22CE'
        : c === 13
        ? 'FF64748B'
        : c === 14
        ? 'FFB45309'
        : c === 15
        ? 'FFC2410C'
        : c === 16
        ? 'FF047857'
        : 'FF1E293B';
    styleExcelCell(cell, {
      bold: true,
      size: 10,
      color: colColor,
      fill: 'FFF1F5F9',
      align: c === 1 ? 'left' : c === 18 ? 'right' : 'center',
    });
  }

  subjects.forEach((subj, idx) => {
    const zebraFill = idx % 2 === 1 ? 'FFFAFAFA' : undefined;
    const rowValues: Array<string | number> = [
      `${subj.code} - ${subj.name} (${subj.credits} Cr)`,
      subj.matrixCounts.O,
      subj.matrixCounts['A+'],
      subj.matrixCounts.A,
      subj.matrixCounts['B+'],
      subj.matrixCounts.B,
      subj.matrixCounts.C,
      subj.matrixCounts.D,
      subj.matrixCounts.E,
      subj.matrixCounts.F,
      subj.matrixCounts.P,
      subj.matrixCounts.X,
      subj.matrixCounts.W,
      subj.matrixCounts.NE,
      subj.matrixCounts.DX,
      subj.passedCount,
      subj.appearedCount,
      `${subj.passPctOfAppeared}%`,
    ];
    const row = ws.addRow(rowValues);
    row.height = 20;
    for (let c = 1; c <= 18; c++) {
      const cell = row.getCell(c);
      const val = Number(rowValues[c - 1]);
      let color = 'FF0F172A';
      let bold = false;
      if (c === 1) {
        bold = true;
      } else if (c === 10 && val > 0) {
        color = 'FFB91C1C';
        bold = true;
      } else if (c === 12 && val > 0) {
        color = 'FF7E22CE';
        bold = true;
      } else if (c === 14 && val > 0) {
        color = 'FFB45309';
        bold = true;
      } else if (c === 15 && val > 0) {
        color = 'FFC2410C';
        bold = true;
      } else if (c === 16) {
        color = 'FF047857';
        bold = true;
      } else if (c === 17) {
        bold = true;
      } else if (c === 18) {
        bold = true;
        color =
          subj.passPctOfAppeared >= 85
            ? 'FF047857'
            : subj.passPctOfAppeared < 60
            ? 'FFB91C1C'
            : 'FF0F172A';
      } else if (c >= 2 && c <= 15 && val === 0) {
        color = 'FF94A3B8';
      }
      styleExcelCell(cell, {
        bold,
        size: 10,
        color,
        fill: zebraFill,
        align: c === 1 ? 'left' : c === 18 ? 'right' : 'center',
        wrapText: c === 1,
      });
    }
  });
}

function addMergedSummaryRow(
  ws: ExcelJS.Worksheet,
  label: string,
  metric: string,
  detail: string,
  opts?: { accent?: boolean }
): void {
  const row = ws.addRow(new Array(18).fill(''));
  row.height = 21;
  const r = row.number;
  ws.mergeCells(r, 1, r, 6);
  ws.mergeCells(r, 7, r, 9);
  ws.mergeCells(r, 10, r, 18);

  const labelCell = row.getCell(1);
  labelCell.value = label;
  const metricCell = row.getCell(7);
  metricCell.value = metric;
  const detailCell = row.getCell(10);
  detailCell.value = detail;

  for (let c = 1; c <= 18; c++) {
    const cell = row.getCell(c);
    if (c <= 6) {
      styleExcelCell(cell, { bold: true, size: 10, color: 'FF334155', fill: 'FFF8FAFC', align: 'left' });
    } else if (c <= 9) {
      styleExcelCell(cell, {
        bold: true,
        size: 10,
        color: opts?.accent ? 'FF047857' : 'FF0F172A',
        fill: opts?.accent ? 'FFECFDF5' : 'FFFFFFFF',
        align: 'center',
      });
    } else {
      styleExcelCell(cell, { size: 10, color: 'FF475569', fill: 'FFFFFFFF', align: 'left' });
    }
  }
}

export async function createAnalysisExcelBuffer(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
): Promise<Uint8Array> {
  const includeAudit = options?.includeAuditSubjects ?? false;
  const activeSubjects = includeAudit
    ? analysis.subjects
    : analysis.subjects.filter((s) => s.isCore);
  const summarySubjects = getOrderedSummarySubjects(analysis, options);
  const tableStudents = options?.studentsToExport ?? analysis.students;
  const { overview } = analysis;

  const wb = new ExcelJS.Workbook();
  wb.creator = 'ClarifySQL';
  wb.created = new Date();

  // Sheet 1: Subject-Wise Tables FIRST (grouped cleanly per batch if multi-batch), then Overall Pass Percentage Summary
  const ws1 = wb.addWorksheet('Result Summary', {
    views: [{ showGridLines: true }],
  });
  ws1.columns = [
    { width: 46 }, // A: Subject
    { width: 6.5 }, // B: O
    { width: 6.5 }, // C: A+
    { width: 6.5 }, // D: A
    { width: 6.5 }, // E: B+
    { width: 6.5 }, // F: B
    { width: 6.5 }, // G: C
    { width: 6.5 }, // H: D
    { width: 6.5 }, // I: E
    { width: 6.5 }, // J: F
    { width: 6.5 }, // K: P
    { width: 6.5 }, // L: X
    { width: 6.5 }, // M: W
    { width: 6.5 }, // N: NE
    { width: 6.5 }, // O: DX
    { width: 8 }, // P: NCP
    { width: 8 }, // Q: NCA
    { width: 11 }, // R: Pass %
  ];

  const oHeader = analysis.hasSGrades ? 'O (S)' : 'O';
  const batchSuffix = analysis.activeBatchLabel ? ` (${analysis.activeBatchLabel})` : '';

  const titleRow = ws1.addRow([`${analysis.datasetName}${batchSuffix} — Semester Result Analysis`]);
  titleRow.height = 26;
  ws1.mergeCells(titleRow.number, 1, titleRow.number, 18);
  styleExcelCell(titleRow.getCell(1), {
    bold: true,
    size: 13,
    color: 'FF0F172A',
    align: 'left',
    border: false,
  });

  const subTitleRow = ws1.addRow([
    `${overview.totalStudents} Students  |  ${overview.standardSemCredits} Credits / Semester  |  Generated ${new Date().toLocaleDateString()}`,
  ]);
  subTitleRow.height = 18;
  ws1.mergeCells(subTitleRow.number, 1, subTitleRow.number, 18);
  styleExcelCell(subTitleRow.getCell(1), {
    size: 9.5,
    color: 'FF475569',
    align: 'left',
    border: false,
  });

  ws1.addRow([]);

  const isMultiBatchCombined = !analysis.activeBatchKey && analysis.batchSummaries.length > 1;

  if (isMultiBatchCombined) {
    for (const batchMeta of analysis.batchSummaries) {
      const batchScoped = createBatchScopedAnalysis(analysis, batchMeta.batchKey);
      const batchSubjects = getOrderedSummarySubjects(batchScoped, options);
      if (batchSubjects.length === 0) continue;

      const bannerRow = ws1.addRow(new Array(18).fill(''));
      bannerRow.height = 22;
      ws1.mergeCells(bannerRow.number, 1, bannerRow.number, 18);
      bannerRow.getCell(1).value = `${batchMeta.batchLabel}  (${batchSubjects.length} subjects · ${batchMeta.studentCount} students)`;
      for (let c = 1; c <= 18; c++) {
        styleExcelCell(bannerRow.getCell(c), {
          bold: true,
          size: 10.5,
          color: 'FF0F172A',
          fill: 'FFE2E8F0',
          align: 'left',
        });
      }

      appendSubjectMatrixBlockToSheet(ws1, oHeader, batchSubjects);

      // Per-batch Overall Pass % strip directly below that batch's subjects using wide merged spans
      const batchStatRow = ws1.addRow(new Array(18).fill(''));
      batchStatRow.height = 21;
      const br = batchStatRow.number;
      ws1.mergeCells(br, 1, br, 5);
      ws1.mergeCells(br, 6, br, 7);
      ws1.mergeCells(br, 8, br, 11);
      ws1.mergeCells(br, 12, br, 15);
      ws1.mergeCells(br, 16, br, 18);

      batchStatRow.getCell(1).value = `Overall ${batchMeta.batchLabel} Pass % (Credits Acq. / Reg.)`;
      batchStatRow.getCell(6).value = `${batchMeta.semesterCreditPassPct}%`;
      batchStatRow.getCell(8).value = `${batchMeta.totalCreditsAcquired.toLocaleString()} / ${batchMeta.totalCreditsRegistered.toLocaleString()} credits`;
      batchStatRow.getCell(12).value = `Student Pass %: ${batchMeta.semesterStudentPassPct}% (${batchMeta.fullPassStudentsCount}/${batchMeta.registeredStudentsCount})`;
      batchStatRow.getCell(16).value = `Mean SGPA: ${batchMeta.avgSgpa.toFixed(2)}`;

      for (let c = 1; c <= 18; c++) {
        const cell = batchStatRow.getCell(c);
        if (c <= 5) {
          styleExcelCell(cell, { bold: true, size: 9.5, color: 'FF334155', fill: 'FFF8FAFC', align: 'left' });
        } else if (c <= 7) {
          styleExcelCell(cell, { bold: true, size: 10, color: 'FF047857', fill: 'FFECFDF5', align: 'center' });
        } else if (c <= 15) {
          styleExcelCell(cell, { size: 9.5, color: 'FF334155', fill: 'FFF8FAFC', align: 'center' });
        } else {
          styleExcelCell(cell, { bold: true, size: 9.5, color: 'FF0F172A', fill: 'FFF8FAFC', align: 'right' });
        }
      }

      ws1.addRow([]);
    }
  } else {
    appendSubjectMatrixBlockToSheet(ws1, oHeader, summarySubjects);
    ws1.addRow([]);
  }

  // Overall Semester Pass Percentage Summary (merged multi-column spans prevent any narrow-column overflow)
  const overallHeadingRow = ws1.addRow(['Overall Semester Pass Percentage Summary']);
  overallHeadingRow.height = 22;
  ws1.mergeCells(overallHeadingRow.number, 1, overallHeadingRow.number, 18);
  styleExcelCell(overallHeadingRow.getCell(1), {
    bold: true,
    size: 11,
    color: 'FF0F172A',
    fill: 'FFE2E8F0',
    align: 'left',
  });
  for (let c = 2; c <= 18; c++) {
    styleExcelCell(overallHeadingRow.getCell(c), { fill: 'FFE2E8F0' });
  }

  addMergedSummaryRow(
    ws1,
    'Overall Semester Pass % (Credits Acquired / Registered)',
    `${overview.semesterCreditPassPct}%`,
    `${overview.totalCreditsAcquired.toLocaleString()} / ${overview.totalCreditsRegistered.toLocaleString()} credits`,
    { accent: true }
  );
  addMergedSummaryRow(
    ws1,
    'Full-Credit Student Pass %',
    `${overview.semesterStudentPassPct}%`,
    `${overview.fullPassStudentsCount} / ${overview.registeredStudentsCount} registered students cleared all credits`
  );
  addMergedSummaryRow(
    ws1,
    'Total Students',
    String(overview.totalStudents),
    `${overview.regularCount} Regular · ${overview.lateralCount} Lateral · ${overview.backlogCount} Backlog`
  );
  addMergedSummaryRow(
    ws1,
    'Mean SGPA / CGPA',
    `${overview.avgSgpa.toFixed(2)} / ${overview.avgCgpa.toFixed(2)}`,
    `Highest SGPA: ${overview.highestSgpa.toFixed(2)}`
  );

  if (isMultiBatchCombined) {
    ws1.addRow([]);
    const bwTitleRow = ws1.addRow(['Batch-Wise Overall Summary']);
    bwTitleRow.height = 22;
    ws1.mergeCells(bwTitleRow.number, 1, bwTitleRow.number, 18);
    for (let c = 1; c <= 18; c++) {
      styleExcelCell(bwTitleRow.getCell(c), {
        bold: true,
        size: 11,
        color: 'FF0F172A',
        fill: 'FFE2E8F0',
        align: 'left',
      });
    }

    // Spans: A (Batch) | B..C (Subjects) | D..E (Students) | F..H (Credits Reg.) | I..K (Credits Acq.) | L..M (Overall Pass %) | N..P (Student Pass %) | Q..R (Mean SGPA)
    const bwHeader = ws1.addRow(new Array(18).fill(''));
    bwHeader.height = 21;
    const bhr = bwHeader.number;
    ws1.mergeCells(bhr, 2, bhr, 3);
    ws1.mergeCells(bhr, 4, bhr, 5);
    ws1.mergeCells(bhr, 6, bhr, 8);
    ws1.mergeCells(bhr, 9, bhr, 11);
    ws1.mergeCells(bhr, 12, bhr, 13);
    ws1.mergeCells(bhr, 14, bhr, 16);
    ws1.mergeCells(bhr, 17, bhr, 18);

    const bwHeadValues: Array<[number, string, 'left' | 'center' | 'right']> = [
      [1, 'Batch', 'left'],
      [2, 'Subjects', 'center'],
      [4, 'Students', 'center'],
      [6, 'Credits Registered', 'center'],
      [9, 'Credits Acquired', 'center'],
      [12, 'Overall Pass %', 'center'],
      [14, 'Student Pass %', 'center'],
      [17, 'Mean SGPA', 'right'],
    ];
    for (const [colIdx, text, align] of bwHeadValues) {
      bwHeader.getCell(colIdx).value = text;
      styleExcelCell(bwHeader.getCell(colIdx), {
        bold: true,
        size: 10,
        color: colIdx === 12 ? 'FF047857' : 'FF1E293B',
        fill: 'FFF1F5F9',
        align,
      });
    }
    for (let c = 1; c <= 18; c++) {
      if (![1, 2, 4, 6, 9, 12, 14, 17].includes(c)) {
        styleExcelCell(bwHeader.getCell(c), { fill: 'FFF1F5F9' });
      }
    }

    analysis.batchSummaries.forEach((b, idx) => {
      const bRow = ws1.addRow(new Array(18).fill(''));
      bRow.height = 20;
      const br = bRow.number;
      const zFill = idx % 2 === 1 ? 'FFFAFAFA' : 'FFFFFFFF';
      ws1.mergeCells(br, 2, br, 3);
      ws1.mergeCells(br, 4, br, 5);
      ws1.mergeCells(br, 6, br, 8);
      ws1.mergeCells(br, 9, br, 11);
      ws1.mergeCells(br, 12, br, 13);
      ws1.mergeCells(br, 14, br, 16);
      ws1.mergeCells(br, 17, br, 18);

      const vals: Array<[number, string | number, 'left' | 'center' | 'right', boolean, string?]> = [
        [1, b.batchLabel, 'left', true],
        [2, b.coreSubjectCount || b.subjectCount, 'center', false],
        [4, b.studentCount, 'center', false],
        [6, b.totalCreditsRegistered, 'center', false],
        [9, b.totalCreditsAcquired, 'center', true],
        [12, `${b.semesterCreditPassPct}%`, 'center', true, 'FF047857'],
        [14, `${b.semesterStudentPassPct}%`, 'center', false],
        [17, b.avgSgpa.toFixed(2), 'right', false],
      ];
      for (let c = 1; c <= 18; c++) {
        styleExcelCell(bRow.getCell(c), { fill: zFill });
      }
      for (const [colIdx, val, align, bold, color] of vals) {
        bRow.getCell(colIdx).value = val;
        styleExcelCell(bRow.getCell(colIdx), {
          bold,
          size: 10,
          color: color ?? 'FF0F172A',
          fill: zFill,
          align,
        });
      }
    });
  }

  // Sheet 2: Additional Analytics (clean Credits & SGPA distribution only)
  const ws2 = wb.addWorksheet('Additional Analytics');
  ws2.columns = [{ width: 36 }, { width: 14 }, { width: 14 }];

  const addSheet2Block = (headers: [string, string, string], items: DistributionBucket[]) => {
    const hr = ws2.addRow(headers);
    hr.height = 21;
    styleExcelCell(hr.getCell(1), { bold: true, fill: 'FFF1F5F9', align: 'left' });
    styleExcelCell(hr.getCell(2), { bold: true, fill: 'FFF1F5F9', align: 'center' });
    styleExcelCell(hr.getCell(3), { bold: true, fill: 'FFF1F5F9', align: 'right' });

    items.forEach((b, idx) => {
      const r = ws2.addRow([b.label, b.count, `${b.pct}%`]);
      r.height = 19;
      const fill = idx % 2 === 1 ? 'FFFAFAFA' : 'FFFFFFFF';
      styleExcelCell(r.getCell(1), { fill, align: 'left' });
      styleExcelCell(r.getCell(2), { fill, align: 'center' });
      styleExcelCell(r.getCell(3), { fill, align: 'right' });
    });
  };

  addSheet2Block(['Credits Acquired Distribution', 'Students', 'Percentage'], analysis.creditBuckets);
  ws2.addRow([]);
  addSheet2Block(['SGPA Performance Bands', 'Students', 'Percentage'], analysis.sgpaBands);

  // Sheet 3: Student-Wise Marks
  const ws3 = wb.addWorksheet('Student-Wise Marks', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  ws3.columns = [
    { width: 7 },
    { width: 15 },
    { width: 28 },
    { width: 13 },
    ...activeSubjects.map(() => ({ width: 15 })),
    { width: 18 },
    { width: 17 },
    { width: 10 },
    { width: 10 },
    { width: 21 },
  ];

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
  const stuHeaderRow = ws3.addRow(stuHeader);
  stuHeaderRow.height = 22;
  for (let c = 1; c <= stuHeader.length; c++) {
    const align =
      c === 1
        ? 'center'
        : c === 2 || c === 3 || c === stuHeader.length
        ? 'left'
        : c <= 4 + activeSubjects.length
        ? 'center'
        : 'right';
    styleExcelCell(stuHeaderRow.getCell(c), {
      bold: true,
      size: 10,
      fill: 'FFF1F5F9',
      align,
    });
  }

  tableStudents.forEach((stu, idx) => {
    const fill = idx % 2 === 1 ? 'FFFAFAFA' : 'FFFFFFFF';
    const rowVals: Array<string | number> = [
      stu.slNo,
      stu.usn,
      stu.name,
      stu.batchType,
      ...activeSubjects.map((s) => {
        const cell = stu.subjects[s.code];
        if (!cell || cell.interpretation.outcome === 'absent') return 'NA';
        return cell.gradePoints !== null
          ? `${cell.interpretation.label} (${cell.gradePoints})`
          : cell.interpretation.label;
      }),
      stu.creditsRequired,
      stu.creditsEarned,
      stu.sgpa !== null ? Number(stu.sgpa.toFixed(2)) : '—',
      stu.cgpa !== null ? Number(stu.cgpa.toFixed(2)) : '—',
      stu.overallStatus,
    ];
    const row = ws3.addRow(rowVals);
    row.height = 19;
    for (let c = 1; c <= rowVals.length; c++) {
      const cell = row.getCell(c);
      const isSubjectCol = c >= 5 && c < 5 + activeSubjects.length;
      const isResultCol = c === rowVals.length;
      const align =
        c === 1 || c === 4 || isSubjectCol
          ? 'center'
          : c === 2 || c === 3 || isResultCol
          ? 'left'
          : 'right';
      let color = 'FF0F172A';
      let bold = false;
      if (isSubjectCol) {
        const txt = String(rowVals[c - 1]);
        if (txt === 'NA') color = 'FF94A3B8';
        else if (txt === 'F' || txt.startsWith('F ')) {
          color = 'FFB91C1C';
          bold = true;
        } else if (txt === 'NE' || txt.startsWith('NE ')) {
          color = 'FFB45309';
          bold = true;
        } else {
          color = 'FF047857';
          bold = true;
        }
      } else if (isResultCol) {
        bold = true;
        color =
          stu.overallStatus === 'All Clear' || stu.overallStatus === 'Audit Only'
            ? 'FF047857'
            : stu.overallStatus === 'Has Backlogs (F)'
            ? 'FFB91C1C'
            : 'FFB45309';
      }
      styleExcelCell(cell, {
        size: 10,
        bold,
        color,
        fill,
        align,
      });
    }
  });

  const rawBuffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(rawBuffer as ArrayBuffer);
}

export async function exportAnalysisExcel(
  analysis: DatasetResultAnalysis,
  options?: ResultExportOptions
): Promise<void> {
  const bytes = await createAnalysisExcelBuffer(analysis, options);
  const blobBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const blob = new Blob([blobBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const batchPart = analysis.activeBatchKey ? `_${analysis.activeBatchKey}` : '';
  const slug = analysis.datasetId.replace(/[^a-z0-9_-]/gi, '_');
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${slug}${batchPart}_result_analysis.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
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
  const summarySubjects = getOrderedSummarySubjects(analysis, options);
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

  // Clean 18-Column Subject-Wise Grade Counts, NCP, NCA & Pass % Table
  const subjectHeaderLabels = [
    { label: 'Subject', align: AlignmentType.LEFT },
    { label: oHeader, align: AlignmentType.CENTER },
    { label: 'A+', align: AlignmentType.CENTER },
    { label: 'A', align: AlignmentType.CENTER },
    { label: 'B+', align: AlignmentType.CENTER },
    { label: 'B', align: AlignmentType.CENTER },
    { label: 'C', align: AlignmentType.CENTER },
    { label: 'D', align: AlignmentType.CENTER },
    { label: 'E', align: AlignmentType.CENTER },
    { label: 'F', align: AlignmentType.CENTER },
    { label: 'P', align: AlignmentType.CENTER },
    { label: 'X', align: AlignmentType.CENTER },
    { label: 'W', align: AlignmentType.CENTER },
    { label: 'NE', align: AlignmentType.CENTER },
    { label: 'DX', align: AlignmentType.CENTER },
    { label: 'NCP', align: AlignmentType.CENTER },
    { label: 'NCA', align: AlignmentType.CENTER },
    { label: 'Pass %', align: AlignmentType.RIGHT },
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
            fontSize: 16,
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
                fontSize: 16,
              }),
              ...SUBJECT_MATRIX_GRADES.map((g) =>
                makeDocCell(String(subj.matrixCounts[g] ?? 0), {
                  align: AlignmentType.CENTER,
                  fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                  color: g === 'F' && subj.matrixCounts.F > 0 ? 'B91C1C' : '111827',
                  fontSize: 16,
                })
              ),
              makeDocCell(String(subj.passedCount), {
                bold: true,
                align: AlignmentType.CENTER,
                fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                color: '047857',
                fontSize: 16,
              }),
              makeDocCell(String(subj.appearedCount), {
                bold: true,
                align: AlignmentType.CENTER,
                fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                color: '1E293B',
                fontSize: 16,
              }),
              makeDocCell(`${subj.passPctOfAppeared}%`, {
                bold: true,
                align: AlignmentType.RIGHT,
                fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                color: subj.passPctOfAppeared >= 85 ? '047857' : subj.passPctOfAppeared < 60 ? 'B91C1C' : '111827',
                fontSize: 16,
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

  const batchWordTable =
    !analysis.activeBatchKey && analysis.batchSummaries.length > 1
      ? new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({
              tableHeader: true,
              children: [
                makeDocCell('Batch', { bold: true, fill: 'F8FAFC', color: '334155', fontSize: 17 }),
                makeDocCell('Subjects', { bold: true, fill: 'F8FAFC', color: '334155', align: AlignmentType.CENTER, fontSize: 17 }),
                makeDocCell('Students', { bold: true, fill: 'F8FAFC', color: '334155', align: AlignmentType.CENTER, fontSize: 17 }),
                makeDocCell('Credits Reg.', { bold: true, fill: 'F8FAFC', color: '334155', align: AlignmentType.RIGHT, fontSize: 17 }),
                makeDocCell('Credits Acq.', { bold: true, fill: 'F8FAFC', color: '334155', align: AlignmentType.RIGHT, fontSize: 17 }),
                makeDocCell('Overall Pass %', { bold: true, fill: 'F8FAFC', color: '334155', align: AlignmentType.RIGHT, fontSize: 17 }),
                makeDocCell('Mean SGPA', { bold: true, fill: 'F8FAFC', color: '334155', align: AlignmentType.RIGHT, fontSize: 17 }),
              ],
            }),
            ...analysis.batchSummaries.map(
              (b, idx) =>
                new TableRow({
                  children: [
                    makeDocCell(b.batchLabel, { bold: true, fill: idx % 2 === 1 ? 'FAFAFA' : undefined, fontSize: 17 }),
                    makeDocCell(String(b.coreSubjectCount || b.subjectCount), {
                      align: AlignmentType.CENTER,
                      fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                      fontSize: 17,
                    }),
                    makeDocCell(String(b.studentCount), {
                      align: AlignmentType.CENTER,
                      fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                      fontSize: 17,
                    }),
                    makeDocCell(b.totalCreditsRegistered.toLocaleString(), {
                      align: AlignmentType.RIGHT,
                      fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                      fontSize: 17,
                    }),
                    makeDocCell(b.totalCreditsAcquired.toLocaleString(), {
                      align: AlignmentType.RIGHT,
                      fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                      fontSize: 17,
                    }),
                    makeDocCell(`${b.semesterCreditPassPct}%`, {
                      bold: true,
                      align: AlignmentType.RIGHT,
                      color: '047857',
                      fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                      fontSize: 17,
                    }),
                    makeDocCell(b.avgSgpa.toFixed(2), {
                      align: AlignmentType.RIGHT,
                      fill: idx % 2 === 1 ? 'FAFAFA' : undefined,
                      fontSize: 17,
                    }),
                  ],
                })
            ),
          ],
        })
      : null;

  const docChildren: Array<Paragraph | Table> = [
    new Paragraph({
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: analysis.activeBatchLabel
            ? `Semester Result Analysis — ${analysis.activeBatchLabel}`
            : 'Semester Result Analysis',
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
          text: `${analysis.datasetName}${
            analysis.activeBatchLabel ? ` (${analysis.activeBatchLabel})` : ''
          }   |   ${overview.totalStudents} Students   |   ${overview.standardSemCredits} Credits / Semester   |   ${new Date().toLocaleDateString()}`,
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
  ];

  if (batchWordTable) {
    docChildren.push(
      new Paragraph({
        spacing: { before: 220, after: 100 },
        children: [
          new TextRun({
            text: 'Batch-Wise Overall Summary',
            bold: true,
            size: 23,
            color: '0F172A',
            font: 'Calibri',
          }),
        ],
      }),
      batchWordTable
    );
  }

  docChildren.push(
    new Paragraph({
      spacing: { before: 260, after: 100 },
      children: [
        new TextRun({
          text: 'Subject-Wise Grade Counts, NCP, NCA & Pass Percentage',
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
          text: 'NCP = No. of Candidates Passed (O, A+, A, B+, B, C, D, E, P) | NCA = No. of Candidates Appeared | Pass % = NCP / NCA × 100. X = Result Withheld, W = Withdrawn, NE = Not Eligible, DX = Dropped / Attendance Shortage.',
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
        children: docChildren,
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
  const batchPart = analysis.activeBatchKey ? `_${analysis.activeBatchKey}` : '';
  const slug = analysis.datasetId.replace(/[^a-z0-9_-]/gi, '_');
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${slug}${batchPart}_result_analysis.docx`;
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
  doc.text(
    analysis.activeBatchLabel
      ? `Semester Grade & Credit Result Analysis — ${analysis.activeBatchLabel}`
      : 'Semester Grade & Credit Result Analysis',
    margin + 4,
    y + 7
  );

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8);
  doc.setTextColor(100, 116, 139);
  const coreCount = analysis.subjects.filter((s) => s.isCore).length;
  doc.text(
    `${analysis.datasetName}${
      analysis.activeBatchLabel ? ` (${analysis.activeBatchLabel})` : ''
    }  ·  ${overview.totalStudents} students  ·  ${overview.standardSemCredits} credits per semester  ·  ${coreCount} core & lab subjects`,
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

  // --- Overall Semester Pass % & KPIs ---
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

  // --- Batch-Wise Overall Summary Table (when viewing combined multi-batch sheet) ---
  if (!analysis.activeBatchKey && analysis.batchSummaries.length > 1) {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9);
    doc.setTextColor(15, 23, 42);
    doc.text('Batch-Wise Overall Summary', margin, y + 3.2);
    autoTable(doc, {
      startY: y + 5,
      margin: { left: margin, right: margin },
      head: [['Batch', 'Subjects', 'Students', 'Credits Reg.', 'Credits Acq.', 'Overall Pass %', 'Student Pass %', 'Mean SGPA']],
      body: analysis.batchSummaries.map((b) => [
        b.batchLabel,
        String(b.coreSubjectCount || b.subjectCount),
        String(b.studentCount),
        b.totalCreditsRegistered.toLocaleString(),
        b.totalCreditsAcquired.toLocaleString(),
        `${b.semesterCreditPassPct}%`,
        `${b.semesterStudentPassPct}%`,
        b.avgSgpa.toFixed(2),
      ]),
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 7,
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
        0: { halign: 'left', fontStyle: 'bold' },
        5: { halign: 'right', fontStyle: 'bold', textColor: [4, 120, 87] },
        6: { halign: 'right' },
        7: { halign: 'right' },
      },
    });
    const prevAutoTable = (doc as unknown as { lastAutoTable?: { finalY?: number } }).lastAutoTable;
    y = (prevAutoTable?.finalY ?? y + 24) + 5;
  }

  // --- Subject-Wise Grade Distribution, NCP, NCA & Pass % Matrix ---
  const summarySubjects = getOrderedSummarySubjects(analysis, options);
  const oLabel = analysis.hasSGrades ? 'O(S)' : 'O';

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text('Subject-Wise Grade Distribution, NCP, NCA & Pass %', margin, y + 3.5);

  const pdfBodyRows: Array<Array<string | { content: string; colSpan: number; styles?: Record<string, unknown> }>> = [];
  const showPdfBatchHeaders =
    !analysis.activeBatchKey &&
    analysis.batchSummaries.length > 1 &&
    (options?.subjectSortByPass ?? 'code') === 'code';
  let lastPdfBatch = '';
  for (const subj of summarySubjects) {
    if (showPdfBatchHeaders && subj.batchKey !== lastPdfBatch) {
      const bMeta = analysis.batchSummaries.find((b) => b.batchKey === subj.batchKey);
      pdfBodyRows.push([
        {
          content: bMeta
            ? `${bMeta.batchLabel}  ·  ${bMeta.coreSubjectCount || bMeta.subjectCount} subjects  ·  ${bMeta.studentCount} students  ·  Overall Pass %: ${bMeta.semesterCreditPassPct}%`
            : subj.batchLabel,
          colSpan: 18,
          styles: {
            fillColor: [226, 232, 240],
            textColor: [15, 23, 42],
            fontStyle: 'bold',
            halign: 'left',
          },
        },
      ]);
      lastPdfBatch = subj.batchKey;
    }
    pdfBodyRows.push([
      `${subj.code} - ${subj.shortName} (${subj.credits} Cr)`,
      String(subj.matrixCounts.O),
      String(subj.matrixCounts['A+']),
      String(subj.matrixCounts.A),
      String(subj.matrixCounts['B+']),
      String(subj.matrixCounts.B),
      String(subj.matrixCounts.C),
      String(subj.matrixCounts.D),
      String(subj.matrixCounts.E),
      String(subj.matrixCounts.F),
      String(subj.matrixCounts.P),
      String(subj.matrixCounts.X),
      String(subj.matrixCounts.W),
      String(subj.matrixCounts.NE),
      String(subj.matrixCounts.DX),
      String(subj.passedCount),
      String(subj.appearedCount),
      `${subj.passPctOfAppeared}%`,
    ]);
  }

  autoTable(doc, {
    startY: y + 5.5,
    margin: { left: margin, right: margin },
    head: [['Subject', oLabel, 'A+', 'A', 'B+', 'B', 'C', 'D', 'E', 'F', 'P', 'X', 'W', 'NE', 'DX', 'NCP', 'NCA', 'Pass %']],
    body: pdfBodyRows,
    theme: 'grid',
    styles: {
      font: 'helvetica',
      fontSize: 6.8,
      cellPadding: 1.4,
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
      0: { cellWidth: 56, halign: 'left', fontStyle: 'bold' },
      15: { cellWidth: 11, fontStyle: 'bold' },
      16: { cellWidth: 11, fontStyle: 'bold' },
      17: { cellWidth: 18, halign: 'right', fontStyle: 'bold' },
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
    'O..E & P = Pass (NCP) · F = Fail · X = Result Withheld · W = Withdrawn · NE = Not Eligible · DX = Dropped · NCA = Appeared · Pass % = NCP / NCA',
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
  const batchPart = analysis.activeBatchKey ? `_${analysis.activeBatchKey}` : '';
  const slug = analysis.datasetId.replace(/[^a-z0-9_-]/gi, '_');
  doc.save(`${slug}${batchPart}_result_analysis.pdf`);
}
