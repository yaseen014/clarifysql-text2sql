import { beforeAll, describe, expect, it } from 'vitest';
import { sqliteEngine } from '../server/db/sqliteEngine';
import { retrieveDatabaseContext } from '../server/pipeline/contextRetrieval';
import type { LLMProvider, UnifiedAnalysisResult } from '../server/pipeline/geminiClient';
import { runClarificationResume, runInitialQuery } from '../server/pipeline/orchestrator';
import { validateSqlAgainstDatasetAndIntent } from '../server/pipeline/sqlValidator';
import { Packer } from 'docx';
import {
  analyzeResultDataset,
  createAnalysisExcelBuffer,
  createAnalysisPdfDoc,
  createAnalysisWordDocument,
  createBatchScopedAnalysis,
  GRADING_SYSTEM_LEGEND,
  interpretGradeSymbol,
  isResultAnalysisDataset,
  SUBJECT_MATRIX_GRADES,
} from '../src/utils/resultAnalysis';
import type {
  ClarificationHistoryItem,
  QueryExecutionResult,
  RetrievedDatabaseContext,
  StructuredIntent,
} from '../src/types/text2sql';

export function createDeterministicMockLLM(): LLMProvider {
  return {
    async analyzeAndPlan(
      question: string,
      context: RetrievedDatabaseContext,
      history: ClarificationHistoryItem[]
    ): Promise<UnifiedAnalysisResult> {
      const combined = history.length > 0
        ? `${question} Clarified criteria: ${history.map((h) => h.answer).join('; ')}`
        : question;
      const q = combined.toLowerCase();

      // Dataset-level record counts (no column name required)
      if (
        /total number of records|how many rows|count all records|how many students|how many vehicles|total records|number of entries/.test(
          q
        )
      ) {
        return {
          rewrittenQuestion: history.length > 0 ? combined : null,
          intent: {
            classification: 'CLEAR',
            queryType: 'dataset_count',
            reason: 'Dataset-level total record count request.',
            requestedOutputs: [],
            metricColumns: [],
            filterColumns: [],
            aggregationFunction: 'COUNT',
            missingConcepts: [],
            ambiguityReasons: [],
            clarificationOptions: [],
          },
          sql: `SELECT COUNT(*) AS total_records FROM ${context.tableName}`,
        };
      }

      // Out-of-scope
      if (q.includes('apple')) {
        return {
          intent: {
            classification: 'OUT_OF_SCOPE',
            queryType: 'unknown',
            reason: 'Apples are unrelated to the active Student Performance dataset.',
            requestedOutputs: [],
            metricColumns: [],
            filterColumns: [],
            missingConcepts: ['apples'],
            ambiguityReasons: [],
            clarificationOptions: [],
          },
          sql: null,
        };
      }

      // Missing column
      if (q.includes('salary')) {
        return {
          intent: {
            classification: 'UNANSWERABLE',
            queryType: 'unknown',
            reason: 'The active dataset has no salary or compensation column.',
            requestedOutputs: ['salary'],
            metricColumns: [],
            filterColumns: [],
            missingConcepts: ['salary'],
            ambiguityReasons: [],
            clarificationOptions: [],
          },
          sql: null,
        };
      }

      // Correlated extremum
      if (q.includes('age') && q.includes('highest') && q.includes('score')) {
        return {
          intent: {
            classification: 'CLEAR',
            queryType: 'correlated_extremum',
            reason: 'Requests age of the student with maximum exam_score.',
            requestedOutputs: ['age'],
            metricColumns: ['exam_score'],
            filterColumns: [],
            orderByColumn: 'exam_score',
            orderDirection: 'DESC',
            limit: 1,
            missingConcepts: [],
            ambiguityReasons: [],
            clarificationOptions: [],
          },
          sql: `SELECT full_name, age, exam_score FROM ${context.tableName} ORDER BY exam_score DESC LIMIT 1`,
        };
      }

      // Average age / average mileage
      if (q.includes('average age')) {
        return {
          intent: {
            classification: 'CLEAR',
            queryType: 'aggregation',
            reason: 'Computes average of age column.',
            requestedOutputs: ['age'],
            metricColumns: ['age'],
            filterColumns: [],
            aggregationFunction: 'AVG',
            missingConcepts: [],
            ambiguityReasons: [],
            clarificationOptions: [],
          },
          sql: `SELECT AVG(age) AS average_age FROM ${context.tableName}`,
        };
      }

      if (q.includes('average mileage')) {
        return {
          intent: {
            classification: 'CLEAR',
            queryType: 'aggregation',
            reason: 'Computes average of mileage column.',
            requestedOutputs: ['mileage'],
            metricColumns: ['mileage'],
            filterColumns: [],
            aggregationFunction: 'AVG',
            missingConcepts: [],
            ambiguityReasons: [],
            clarificationOptions: [],
          },
          sql: `SELECT AVG(mileage) AS average_mileage FROM ${context.tableName}`,
        };
      }

      // Ambiguous vague term without metric specified
      if ((q.includes('best') || q.includes('top-performing')) && !q.includes('exam_score') && !q.includes('gpa') && history.length === 0) {
        return {
          intent: {
            classification: 'AMBIGUOUS',
            queryType: 'ranking',
            reason: '"best" is ambiguous across multiple performance metrics (gpa, exam_score, attendance_pct) and lacks a count limit.',
            requestedOutputs: ['full_name'],
            metricColumns: ['gpa', 'exam_score'],
            filterColumns: [],
            missingConcepts: [],
            ambiguityReasons: ['Multiple performance columns exist: gpa and exam_score.', 'Result limit not specified.'],
            clarificationQuestion: 'Which metric should define "best students", and how many would you like to see?',
            clarificationOptions: ['Top 5 by highest exam_score', 'Top 5 by highest gpa', 'Students with gpa >= 3.8'],
          },
          sql: null,
        };
      }

      // Clarified ranking
      if (q.includes('exam_score')) {
        return {
          rewrittenQuestion: history.length > 0 ? combined : null,
          intent: {
            classification: 'CLEAR',
            queryType: 'ranking',
            reason: 'Clarified ranking by exam_score DESC LIMIT 5.',
            requestedOutputs: ['full_name', 'department', 'exam_score'],
            metricColumns: ['exam_score'],
            filterColumns: [],
            orderByColumn: 'exam_score',
            orderDirection: 'DESC',
            limit: 5,
            missingConcepts: [],
            ambiguityReasons: [],
            clarificationOptions: [],
          },
          sql: `SELECT full_name, department, exam_score FROM ${context.tableName} ORDER BY exam_score DESC LIMIT 5`,
        };
      }

      return {
        rewrittenQuestion: history.length > 0 ? combined : null,
        intent: {
          classification: 'CLEAR',
          queryType: 'lookup_filter',
          reason: 'General clear query.',
          requestedOutputs: context.allColumnNames.slice(0, 3),
          metricColumns: [],
          filterColumns: [],
          limit: 10,
          missingConcepts: [],
          ambiguityReasons: [],
          clarificationOptions: [],
        },
        sql: `SELECT * FROM ${context.tableName} LIMIT 10`,
      };
    },

    async repairSql(_question, intent, _failedSql, _errors, context): Promise<string> {
      if (intent.queryType === 'correlated_extremum') {
        return `SELECT full_name, age, exam_score FROM ${context.tableName} ORDER BY exam_score DESC LIMIT 1`;
      }
      return `SELECT COUNT(*) AS total_records FROM ${context.tableName}`;
    },

    async generateNaturalLanguageAnswer(_q, _sql, execution: QueryExecutionResult): Promise<string> {
      return `Returned ${execution.rowCount} row(s): ${JSON.stringify(execution.rows[0] ?? {})}`;
    },
  };
}

describe('Text-to-SQL Reliability & Ambiguity Pipeline', () => {
  beforeAll(async () => {
    await sqliteEngine.init();
  });

  const mockLlm = createDeterministicMockLLM();

  it('recognizes dataset-level record count questions and returns exact count (60)', async () => {
    const prompts = [
      'What is the total number of records in Student Performance Data?',
      'How many rows are in this dataset?',
      'Count all records.',
      'How many students are there?',
    ];

    for (const q of prompts) {
      const res = await runInitialQuery('student_performance_data', q, mockLlm);
      expect(res.classification).toBe('CLEAR');
      expect(res.status).toBe('COMPLETED');
      expect(res.sql).toMatch(/COUNT\s*\(\s*\*\s*\)/i);
      expect(res.execution?.rows[0]?.total_records).toBe(60);
    }
  });

  it('computes AVG(age) for "What is the average age?" rather than returning raw rows', async () => {
    const res = await runInitialQuery('student_performance_data', 'What is the average age?', mockLlm);
    expect(res.status).toBe('COMPLETED');
    expect(res.sql).toMatch(/AVG\s*\(\s*age\s*\)/i);
    expect(res.execution?.rowCount).toBe(1);
    const avgAge = Number(res.execution?.rows[0]?.average_age);
    expect(avgAge).toBeGreaterThan(18);
    expect(avgAge).toBeLessThan(25);
  });

  it('rejects out-of-scope questions ("Give me the name of five apples") with zero SQL', async () => {
    const res = await runInitialQuery('student_performance_data', 'Give me the name of five apples', mockLlm);
    expect(res.classification).toBe('OUT_OF_SCOPE');
    expect(res.status).toBe('REJECTED');
    expect(res.sql).toBeNull();
    expect(res.execution).toBeNull();
  });

  it('rejects missing-column questions without guessing SQL', async () => {
    const res = await runInitialQuery('student_performance_data', 'What is the average salary of students?', mockLlm);
    expect(res.classification).toBe('UNANSWERABLE');
    expect(res.status).toBe('REJECTED');
    expect(res.sql).toBeNull();
  });

  it('pauses on ambiguous queries ("Who are the best students?") and resumes cleanly with rewritten intent', async () => {
    const step1 = await runInitialQuery('student_performance_data', 'Who are the best students?', mockLlm);
    expect(step1.classification).toBe('AMBIGUOUS');
    expect(step1.status).toBe('NEEDS_CLARIFICATION');
    expect(step1.intent.clarificationOptions.length).toBeGreaterThan(0);
    expect(step1.sql).toBeNull();

    const step2 = await runClarificationResume(step1.sessionId, 'Top 5 by highest exam_score', mockLlm);
    expect(step2.status).toBe('COMPLETED');
    expect(step2.rewrittenQuestion).toContain('Who are the best students?');
    expect(step2.rewrittenQuestion).toContain('exam_score');
    expect(step2.sql).toMatch(/ORDER\s+BY\s+exam_score\s+DESC\s+LIMIT\s+5/i);
    expect(step2.execution?.rowCount).toBe(5);
    expect(step2.execution?.rows[0]?.exam_score).toBe(99);
  });

  it('catches MAX(age) semantic bug on correlated extremum queries and triggers intent-preserving repair', async () => {
    const dataset = sqliteEngine.getDataset('student_performance_data')!;
    const badSql = 'SELECT MAX(age) FROM student_performance_data';
    const intent: StructuredIntent = {
      classification: 'CLEAR',
      queryType: 'correlated_extremum',
      reason: 'Age of student with highest exam_score',
      requestedOutputs: ['age'],
      metricColumns: ['exam_score'],
      filterColumns: [],
      orderByColumn: 'exam_score',
      orderDirection: 'DESC',
      limit: 1,
      missingConcepts: [],
      ambiguityReasons: [],
      clarificationOptions: [],
    };
    const report = validateSqlAgainstDatasetAndIntent(badSql, dataset, intent);
    expect(report.valid).toBe(false);
    expect(report.semanticValid).toBe(false);

    const buggyGeneratorLlm: LLMProvider = {
      ...mockLlm,
      async analyzeAndPlan() {
        return {
          intent,
          sql: 'SELECT MAX(age) AS max_age FROM student_performance_data',
        };
      },
    };
    const repairedRes = await runInitialQuery(
      'student_performance_data',
      'What is the age of the student with the highest exam score?',
      buggyGeneratorLlm
    );
    expect(repairedRes.status).toBe('COMPLETED');
    expect(repairedRes.repaired).toBe(true);
    expect(repairedRes.sql).toMatch(/ORDER\s+BY\s+exam_score\s+DESC\s+LIMIT\s+1/i);
    expect(repairedRes.execution?.rows[0]?.age).toBe(19);
  });

  it('blocks unsafe SQL, unauthorized tables, and unknown columns at AST level', () => {
    const dataset = sqliteEngine.getDataset('student_performance_data')!;
    const clearIntent: StructuredIntent = {
      classification: 'CLEAR',
      queryType: 'lookup_filter',
      reason: 'Lookup',
      requestedOutputs: [],
      metricColumns: [],
      filterColumns: [],
      missingConcepts: [],
      ambiguityReasons: [],
      clarificationOptions: [],
    };

    expect(
      validateSqlAgainstDatasetAndIntent('DROP TABLE student_performance_data', dataset, clearIntent).valid
    ).toBe(false);
    expect(
      validateSqlAgainstDatasetAndIntent('SELECT * FROM sqlite_master', dataset, clearIntent).valid
    ).toBe(false);
    expect(
      validateSqlAgainstDatasetAndIntent('SELECT * FROM ecommerce_orders', dataset, clearIntent).valid
    ).toBe(false);
    expect(
      validateSqlAgainstDatasetAndIntent('SELECT salary FROM student_performance_data', dataset, clearIntent).valid
    ).toBe(false);
    expect(
      validateSqlAgainstDatasetAndIntent('SELECT COUNT(*) FROM student_performance_data; DELETE FROM student_performance_data', dataset, clearIntent).valid
    ).toBe(false);
  });

  it('generalizes across arbitrary uploaded CSV datasets and retrieves live DB values', async () => {
    const csvContent = [
      'vehicle_id,fleet_region,mileage,fuel_type',
      'VH-1,Midwest,42000,Hybrid',
      'VH-2,Northeast,68000,Electric',
      'VH-3,Midwest,55000,Diesel',
    ].join('\n');

    const uploaded = sqliteEngine.importUploadedFile('fleet_vehicles.csv', Buffer.from(csvContent, 'utf-8'));
    expect(uploaded.rowCount).toBe(3);

    const ctx = retrieveDatabaseContext('Show Hybrid vehicles in Midwest', uploaded, true);
    expect(ctx.retrievedColumns.find((c) => c.name === 'fuel_type')?.matchedValues).toContain('Hybrid');

    const countRes = await runInitialQuery(uploaded.id, 'How many rows are in this dataset?', mockLlm);
    expect(countRes.status).toBe('COMPLETED');
    expect(countRes.execution?.rows[0]?.total_records).toBe(3);

    const avgRes = await runInitialQuery(uploaded.id, 'What is the average mileage?', mockLlm);
    expect(avgRes.status).toBe('COMPLETED');
    expect(avgRes.execution?.rows[0]?.average_mileage).toBe(55000);
  });

  it('fails safely without generating guessed SQL when Gemini errors', async () => {
    const failingLlm: LLMProvider = {
      ...mockLlm,
      async analyzeAndPlan() {
        throw new Error('429 RESOURCE_EXHAUSTED');
      },
    };
    const res = await runInitialQuery('student_performance_data', 'What is the average age?', failingLlm);
    expect(res.status).toBe('ERROR');
    expect(res.sql).toBeNull();
    expect(res.execution).toBeNull();
    expect(res.errorMessage).toContain('429');
  });

  it('imports Excel (.xlsx) files with empty first sheets, blank trailing rows, and JSON parsed rows', async () => {
    const XLSX = await import('xlsx');
    const wb = XLSX.utils.book_new();
    const emptySheet = XLSX.utils.aoa_to_sheet([]);
    const dataSheet = XLSX.utils.json_to_sheet([
      { Item: 'Widget A', Price: 25.5, Units: 10 },
      { Item: null, Price: null, Units: null },
      { Item: 'Widget B', Price: 40, Units: 5 },
    ]);
    XLSX.utils.book_append_sheet(wb, emptySheet, 'Cover');
    XLSX.utils.book_append_sheet(wb, dataSheet, 'Inventory');
    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

    const uploadedXlsx = sqliteEngine.importUploadedFile('my_excel_data.xlsx', buffer);
    expect(uploadedXlsx.rowCount).toBe(2);
    expect(uploadedXlsx.columns.map((c) => c.name)).toEqual(['item', 'price', 'units']);

    const viaJson = sqliteEngine.importParsedRows('my_excel_json.xlsx', [
      { Department: 'CS', Budget: 12000 },
      { Department: '', Budget: '' },
      { Department: 'Math', Budget: 9000 },
    ], 'Sheet2');
    expect(viaJson.rowCount).toBe(2);
    expect(viaJson.name).toContain('Sheet2');
  });

  it('loads the built-in 170-student MSRIT CSE Sem-3 Grade Report dataset with exact sparse columns and metrics', async () => {
    const msrit = sqliteEngine.getDataset('msrit_cse_sem3_results_2022');
    expect(msrit).toBeDefined();
    expect(msrit!.rowCount).toBe(170);
    expect(msrit!.columns.length).toBe(33);

    const ctx = retrieveDatabaseContext('What is the highest SGPA and CGPA in CS32 Data Structures?', msrit!, true);
    expect(ctx.retrievedColumns.length).toBe(33);
    expect(ctx.allColumnNames).toContain('sgpa');
    expect(ctx.allColumnNames).toContain('cgpa');
    expect(ctx.allColumnNames).toContain('cs32_data_structures_grade');

    const countRes = await runInitialQuery('msrit_cse_sem3_results_2022', 'How many students are there?', mockLlm);
    expect(countRes.status).toBe('COMPLETED');
    expect(countRes.execution?.rows[0]?.total_records).toBe(170);

    const topSgpaRes = sqliteEngine.executeReadOnlyQuery(
      'msrit_cse_sem3_results_2022',
      'SELECT usn, name, sgpa, cgpa FROM msrit_cse_sem3_results_2022 ORDER BY sgpa DESC LIMIT 1'
    );
    expect(topSgpaRes.rows[0]).toEqual({
      usn: '1MS20CS023',
      name: 'ARNAV A RAJESH',
      sgpa: 9.88,
      cgpa: 9.95,
    });

    const sparseRes = sqliteEngine.executeReadOnlyQuery(
      'msrit_cse_sem3_results_2022',
      "SELECT usn, cs35_add_grade, cs35_add_gp, cs33_old_dms_grade, cs33_old_dms_gp FROM msrit_cse_sem3_results_2022 WHERE sl_no = 1"
    );
    expect(sparseRes.rows[0]).toEqual({
      usn: '1MS16CS012',
      cs35_add_grade: 'C',
      cs35_add_gp: 24,
      cs33_old_dms_grade: 'C',
      cs33_old_dms_gp: 24,
    });

    const lateralRes = sqliteEngine.executeReadOnlyQuery(
      'msrit_cse_sem3_results_2022',
      "SELECT COUNT(*) AS cnt FROM msrit_cse_sem3_results_2022 WHERE am31_add_math1_grade = 'Pass'"
    );
    expect(lateralRes.rows[0]?.cnt).toBe(12);
  });

  it('computes accurate subject matrix (O..P, X, W, NE, DX, NCP, NCA, Pass %), semester credit pass %, Word, Excel & PDF exports', async () => {
    const msrit = sqliteEngine.getDataset('msrit_cse_sem3_results_2022')!;
    const { rows } = sqliteEngine.getAnalysisRows('msrit_cse_sem3_results_2022');
    expect(rows.length).toBe(170);

    expect(GRADING_SYSTEM_LEGEND.some((g) => g.symbol === 'X')).toBe(true);
    expect(GRADING_SYSTEM_LEGEND.some((g) => g.symbol === 'W')).toBe(true);
    expect(GRADING_SYSTEM_LEGEND.some((g) => g.symbol === 'DX')).toBe(true);
    expect(SUBJECT_MATRIX_GRADES).toEqual(['O', 'A+', 'A', 'B+', 'B', 'C', 'D', 'E', 'F', 'P', 'X', 'W', 'NE', 'DX']);

    expect(interpretGradeSymbol('O').meaning).toBe('Outstanding');
    expect(interpretGradeSymbol('S').matrixKey).toBe('O');
    expect(interpretGradeSymbol('E').matrixKey).toBe('E');
    expect(interpretGradeSymbol('E').outcome).toBe('pass');
    expect(interpretGradeSymbol('P').matrixKey).toBe('P');
    expect(interpretGradeSymbol('P').outcome).toBe('pass');
    expect(interpretGradeSymbol('F').outcome).toBe('fail');
    expect(interpretGradeSymbol('X').outcome).toBe('withheld');
    expect(interpretGradeSymbol('W').outcome).toBe('withdrawn');
    expect(interpretGradeSymbol('NE').outcome).toBe('ne');
    expect(interpretGradeSymbol('DX').outcome).toBe('dx');
    expect(interpretGradeSymbol(null).matrixKey).toBeNull();
    expect(interpretGradeSymbol('NA').matrixKey).toBeNull();

    const analysis = analyzeResultDataset(msrit, rows);
    expect(analysis.isSupported).toBe(true);
    expect(analysis.overview.totalStudents).toBe(170);
    expect(analysis.overview.standardSemCredits).toBe(25);
    expect(analysis.overview.totalCreditsRegistered).toBeGreaterThan(0);
    expect(analysis.overview.totalCreditsAcquired).toBeGreaterThan(0);
    expect(analysis.overview.semesterCreditPassPct).toBe(
      Number(
        ((analysis.overview.totalCreditsAcquired / analysis.overview.totalCreditsRegistered) * 100).toFixed(2)
      )
    );
    expect(analysis.overview.studentsWithFullCredits).toBe(124);

    const cs32 = analysis.subjectSummaries.find((s) => s.code === 'CS32')!;
    expect(cs32.credits).toBe(4);
    expect(cs32.passedCount).toBe(152); // NCP
    expect(cs32.failedCount).toBe(9);
    expect(cs32.neCount).toBe(2);
    expect(cs32.absentCount).toBe(7);
    expect(cs32.appearedCount).toBe(161); // NCA
    expect(cs32.passPctOfAppeared).toBe(94.41);
    const matrixSum = SUBJECT_MATRIX_GRADES.reduce((s, g) => s + cs32.matrixCounts[g], 0);
    expect(matrixSum + cs32.absentCount).toBe(170);

    // Sparse empty cells on Sl No 1 (1MS16CS012) safely map to NA (matrixKey: null) without error
    const sl1 = analysis.students.find((s) => s.slNo === 1)!;
    expect(sl1.subjects.CS32.interpretation.outcome).toBe('absent');
    expect(sl1.subjects.CS35.interpretation.label).toBe('C');

    // Word (.docx) export
    const wordDoc = createAnalysisWordDocument(analysis);
    const wordBuf = await Packer.toBuffer(wordDoc);
    expect(wordBuf.subarray(0, 2).toString('utf8')).toBe('PK');

    // Excel (.xlsx) export — Subject-Wise table comes first (ending with NCP, NCA, Pass %), centered alignment, then pass % stats
    const excelBytes = await createAnalysisExcelBuffer(analysis);
    const XLSX = await import('xlsx');
    const wb = XLSX.read(Buffer.from(excelBytes), { type: 'buffer' });
    expect(wb.SheetNames).toEqual(['Result Summary', 'Additional Analytics', 'Student-Wise Marks']);
    const sheet1Aoa = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Result Summary'], { header: 1 });
    const tableHeaderIdx = sheet1Aoa.findIndex(
      (r) => r[0] === 'Subject' && r[15] === 'NCP' && r[16] === 'NCA' && r[17] === 'Pass %'
    );
    const summaryIdx = sheet1Aoa.findIndex((r) => r[0] === 'Overall Semester Pass Percentage Summary');
    expect(tableHeaderIdx).toBeGreaterThan(-1);
    expect(summaryIdx).toBeGreaterThan(tableHeaderIdx);
    expect(sheet1Aoa.some((r) => String(r[0] ?? '').includes('Grading Scale'))).toBe(false);

    // PDF export
    const pdfDoc = createAnalysisPdfDoc(analysis);
    expect(pdfDoc.getNumberOfPages()).toBeGreaterThan(1);
    const pdfText = pdfDoc.output();
    expect(pdfText.startsWith('%PDF-')).toBe(true);
  });

  it('calculates NCP, NCA, and Pass % accurately across O..P, F, X, W, NE, and DX grades', () => {
    const customDs = sqliteEngine.importParsedRows('grading_scale_verification.csv', [
      { USN: '1MS23CS001', Name: 'Stu 1', '22CS41 [4 Cr] Grade': 'O' },
      { USN: '1MS23CS002', Name: 'Stu 2', '22CS41 [4 Cr] Grade': 'E' },
      { USN: '1MS23CS003', Name: 'Stu 3', '22CS41 [4 Cr] Grade': 'P' },
      { USN: '1MS23CS004', Name: 'Stu 4', '22CS41 [4 Cr] Grade': 'F' },
      { USN: '1MS23CS005', Name: 'Stu 5', '22CS41 [4 Cr] Grade': 'X' },
      { USN: '1MS23CS006', Name: 'Stu 6', '22CS41 [4 Cr] Grade': 'W' },
      { USN: '1MS23CS007', Name: 'Stu 7', '22CS41 [4 Cr] Grade': 'NE' },
      { USN: '1MS23CS008', Name: 'Stu 8', '22CS41 [4 Cr] Grade': 'DX' },
    ]);
    const { rows } = sqliteEngine.getAnalysisRows(customDs.id);
    const analysis = analyzeResultDataset(customDs, rows);
    const sub = analysis.subjectSummaries[0];

    expect(sub.matrixCounts.O).toBe(1);
    expect(sub.matrixCounts.E).toBe(1);
    expect(sub.matrixCounts.P).toBe(1);
    expect(sub.matrixCounts.F).toBe(1);
    expect(sub.matrixCounts.X).toBe(1);
    expect(sub.matrixCounts.W).toBe(1);
    expect(sub.matrixCounts.NE).toBe(1);
    expect(sub.matrixCounts.DX).toBe(1);
    expect(sub.passedCount).toBe(3); // NCP = O + E + P
    expect(sub.appearedCount).toBe(5); // NCA = NCP (3) + F (1) + X (1)
    expect(sub.passPctOfAppeared).toBe(60); // 3 / 5 * 100
  });

  it('auto-detects and analyzes any uploaded MSRIT semester sheet (including title banners & merged GR/GP rows) across Query Studio & Result Analysis', async () => {
    const XLSX = await import('xlsx');
    const wb = XLSX.utils.book_new();
    // Simulate real multi-row MSRIT Excel report for Sem-5 with title banners & merged 2-row headers
    const sheet = XLSX.utils.aoa_to_sheet([
      ['M.S. RAMAIAH INSTITUTE OF TECHNOLOGY, BENGALURU'],
      ['PROVISIONAL GRADE REPORT - SEMESTER V CSE (2024)'],
      [],
      ['Sl No', 'USN', 'Name', '21CS51', null, '21CS52', null, '21CSL57', null, 'Credits Registered', 'Credits Acquired', 'SGPA', 'CGPA'],
      [null, null, null, 'GR', 'GP', 'GR', 'GP', 'GR', 'GP', null, null, null, null],
      [1, '1MS22CS001', 'AARAV SHARMA', 'O', 40, 'A+', 27, 'O', 10, 8, 8, 9.63, 9.4],
      [2, '1MS22CS002', 'DIYA RAO', 'B+', 28, 'F', 0, null, null, 8, 4, 3.5, 7.1],
      [3, '1MS22CS003', 'ROHAN K', 'NE', null, 'C+', 16.5, 'A', 8, 8, 4, 3.06, 6.85],
    ]);
    sheet['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 12 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 12 } },
      { s: { r: 3, c: 3 }, e: { r: 3, c: 4 } },
      { s: { r: 3, c: 5 }, e: { r: 3, c: 6 } },
      { s: { r: 3, c: 7 }, e: { r: 3, c: 8 } },
    ];
    XLSX.utils.book_append_sheet(wb, sheet, 'Sem5');
    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

    const customDs = sqliteEngine.importUploadedFile('msrit_sem5_results.xlsx', buffer);
    expect(customDs.rowCount).toBe(3);
    expect(isResultAnalysisDataset(customDs)).toBe(true);

    // Query Studio works directly on uploaded Sem-5 sheet
    const countRes = await runInitialQuery(customDs.id, 'How many students are in this dataset?', mockLlm);
    expect(countRes.status).toBe('COMPLETED');
    expect(countRes.execution?.rows[0]?.total_records).toBe(3);

    const avgRes = sqliteEngine.executeReadOnlyQuery(
      customDs.id,
      `SELECT SUM(credits_acquired) AS acq, SUM(credits_registered) AS reg FROM "${customDs.tableName}"`
    );
    expect(avgRes.rows[0]).toEqual({ acq: 16, reg: 24 });

    // Result Analysis works cleanly on uploaded Sem-5 sheet
    const { rows } = sqliteEngine.getAnalysisRows(customDs.id);
    const analysis = analyzeResultDataset(customDs, rows);
    expect(analysis.isSupported).toBe(true);
    expect(analysis.subjects.map((s) => s.code)).toEqual(['21CS51', '21CS52', '21CSL57']);
    // Credits inferred directly from GP / grade points: 40/10=4, 27/9=3, 10/10=1
    expect(analysis.subjects.map((s) => s.credits)).toEqual([4, 3, 1]);
    expect(analysis.overview.standardSemCredits).toBe(8);
    expect(analysis.overview.totalCreditsRegistered).toBe(24);
    expect(analysis.overview.totalCreditsAcquired).toBe(16);
    expect(analysis.overview.semesterCreditPassPct).toBe(66.67);
    expect(analysis.students[1].subjects['21CSL57'].interpretation.outcome).toBe('absent');
  });

  it('imports a multi-page MSRIT Provisional Grade Report PDF directly into SQLite for both Query Studio & Result Analysis', async () => {
    const fs = await import('fs');
    const pdfBuf = fs.readFileSync('public/assets/aistudio/result_sheet_msrit_a4700f78.pdf');
    const pdfDs = await sqliteEngine.importUploadedPdfFile('result_sheet_msrit_sem3.pdf', pdfBuf);

    expect(pdfDs.rowCount).toBe(170);
    expect(isResultAnalysisDataset(pdfDs)).toBe(true);

    // Query Studio queries work directly against imported PDF SQLite table
    const countRes = await runInitialQuery(pdfDs.id, 'How many students are there?', mockLlm);
    expect(countRes.status).toBe('COMPLETED');
    expect(countRes.execution?.rows[0]?.total_records).toBe(170);

    const topRes = sqliteEngine.executeReadOnlyQuery(
      pdfDs.id,
      `SELECT usn, name, sgpa FROM "${pdfDs.tableName}" ORDER BY sgpa DESC LIMIT 1`
    );
    expect(topRes.rows[0]?.usn).toBe('1MS20CS023');
    expect(topRes.rows[0]?.sgpa).toBe(9.88);

    // Result Analysis computes accurately from imported PDF table
    const { rows } = sqliteEngine.getAnalysisRows(pdfDs.id);
    const analysis = analyzeResultDataset(pdfDs, rows);
    expect(analysis.isSupported).toBe(true);
    expect(analysis.overview.totalStudents).toBe(170);
    expect(analysis.overview.standardSemCredits).toBe(25);
    expect(analysis.overview.studentsWithFullCredits).toBe(124);

    const cs32 = analysis.subjectSummaries.find((s) => s.code === 'CS32')!;
    expect(cs32.credits).toBe(4);
    expect(cs32.passedCount).toBe(152); // NCP
    expect(cs32.appearedCount).toBe(161); // NCA
    expect(cs32.passPctOfAppeared).toBe(94.41);
  });

  it('groups multi-batch MSRIT schemes (e.g. 24CS43 -> 24 Batch, 20CS43 -> 20 Batch) and isolates batch-wise pass percentages & exports', async () => {
    const XLSX = await import('xlsx');
    const wb = XLSX.utils.book_new();
    // Simulate sheet with both 24 Batch (regular) and 20 Batch (backlog) courses, plus repeated page header & 1 mixed student
    const sheet = XLSX.utils.aoa_to_sheet([
      ['Sl No', 'USN', 'Name', '24CS41 [4 Cr]', '24CS43 [3 Cr]', '20CS41 [4 Cr]', '20CS43 [3 Cr]', 'Credits Registered', 'Credits Acquired', 'SGPA'],
      [1, '1MS24CS001', 'AARAV M', 'O', 'A+', null, null, 7, 7, 9.57],
      [2, '1MS24CS002', 'BHAVYA R', 'A', 'F', null, null, 7, 4, 4.57],
      // Repeated header row from PDF->Excel conversion should be ignored automatically
      ['Sl No', 'USN', 'Name', '24CS41 [4 Cr]', '24CS43 [3 Cr]', '20CS41 [4 Cr]', '20CS43 [3 Cr]', 'Credits Registered', 'Credits Acquired', 'SGPA'],
      // Mixed student taking 24CS41 (pass 4Cr) + backlog 20CS43 (fail 0/3Cr)
      [3, '1MS24CS003', 'CHETAN K', 'B+', null, null, 'F', 7, 4, 4.0],
      // Pure 20 Batch backlog student taking 20CS41 (pass 4Cr) + 20CS43 (pass 3Cr)
      [4, '1MS20CS099', 'DEEPAK S', null, null, 'B', 'A', 7, 7, 6.86],
    ]);
    XLSX.utils.book_append_sheet(wb, sheet, 'MultiBatch');
    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

    const ds = sqliteEngine.importUploadedFile('multi_batch_sem4.xlsx', buffer);
    expect(ds.rowCount).toBe(4); // Repeated header dropped cleanly

    const { rows } = sqliteEngine.getAnalysisRows(ds.id);
    const analysis = analyzeResultDataset(ds, rows);
    expect(analysis.hasMultiSchemeBatches).toBe(true);
    expect(analysis.batchSummaries.map((b) => b.batchKey)).toEqual(['24', '20']);
    expect(analysis.batchSummaries.map((b) => b.batchLabel)).toEqual(['24 Batch', '20 Batch']);

    // 24 Batch isolated: Sl 1 (7/7), Sl 2 (4/7), Sl 3 (only 24CS41=4/4) => 15 acquired / 18 registered = 83.33%
    const batch24 = createBatchScopedAnalysis(analysis, '24');
    expect(batch24.activeBatchLabel).toBe('24 Batch');
    expect(batch24.overview.totalStudents).toBe(3);
    expect(batch24.subjectSummaries.map((s) => s.code)).toEqual(['24CS41', '24CS43']);
    expect(batch24.overview.totalCreditsRegistered).toBe(18);
    expect(batch24.overview.totalCreditsAcquired).toBe(15);
    expect(batch24.overview.semesterCreditPassPct).toBe(83.33);

    // 20 Batch isolated: Sl 3 (only 20CS43=0/3), Sl 4 (7/7) => 7 acquired / 10 registered = 70%
    const batch20 = createBatchScopedAnalysis(analysis, '20');
    expect(batch20.activeBatchLabel).toBe('20 Batch');
    expect(batch20.overview.totalStudents).toBe(2);
    expect(batch20.subjectSummaries.map((s) => s.code)).toEqual(['20CS41', '20CS43']);
    expect(batch20.overview.totalCreditsRegistered).toBe(10);
    expect(batch20.overview.totalCreditsAcquired).toBe(7);
    expect(batch20.overview.semesterCreditPassPct).toBe(70);

    // Exports include batch summary & scoped batch data cleanly
    const excelBytes = await createAnalysisExcelBuffer(analysis);
    const wbExport = XLSX.read(Buffer.from(excelBytes), { type: 'buffer' });
    const s1 = XLSX.utils.sheet_to_json<unknown[]>(wbExport.Sheets['Result Summary'], { header: 1 });
    expect(s1.some((r) => r[0] === 'Batch-Wise Overall Summary')).toBe(true);

    const wordDoc24 = createAnalysisWordDocument(batch24);
    const wordBuf24 = await Packer.toBuffer(wordDoc24);
    expect(wordBuf24.subarray(0, 2).toString('utf8')).toBe('PK');

    const pdf24 = createAnalysisPdfDoc(batch24);
    expect(pdf24.output().startsWith('%PDF-')).toBe(true);
  });

  it('keeps identical-named subjects separated by batch code prefix (24CS.., 23CS.., 20CS..) across 3-row headers and exports centered Excel cells with zero column shift', async () => {
    const XLSX = await import('xlsx');
    const ExcelJS = (await import('exceljs')).default;
    const wb = XLSX.utils.book_new();
    // 3-row header: Row 1 = Course Code (24CS41, 23CS41, 20CS41), Row 2 = Identical Subject Name, Row 3 = GR/GP
    // Plus inline code header ("Operating Systems (24CS42) Grade") and bracketed grade header ("24CS43 Grade [4 Cr]")
    const sheet = XLSX.utils.aoa_to_sheet([
      ['M.S. RAMAIAH INSTITUTE OF TECHNOLOGY - CSE'],
      ['Sl No', 'USN', 'Name', '24CS41', null, 'Operating Systems (24CS42) Grade', '24CS43 Grade [4 Cr]', '23CS41', null, '20CS41', null, 'Credits Registered', 'Credits Acquired', 'SGPA'],
      [null, null, null, 'Design & Analysis of Algorithms', null, null, null, 'Design & Analysis of Algorithms', null, 'Design & Analysis of Algorithms', null, null, null, null],
      [null, null, null, 'GR', 'GP', null, null, 'GR', 'GP', 'GR', 'GP', null, null, null],
      [1, '1MS24CS001', 'ANANYA R', 'O', 40, 'A+', 'A', null, null, null, null, 12, 12, 9.0],
      [2, '1MS23CS010', 'KARTHIK V', null, null, null, null, 'B+', 28, null, null, 4, 4, 7.0],
      [3, '1MS20CS055', 'NAVEEN P', null, null, null, null, null, null, 'F', 0, 4, 0, 0.0],
    ]);
    sheet['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 13 } },
      { s: { r: 1, c: 3 }, e: { r: 1, c: 4 } },
      { s: { r: 2, c: 3 }, e: { r: 2, c: 4 } },
      { s: { r: 1, c: 7 }, e: { r: 1, c: 8 } },
      { s: { r: 2, c: 7 }, e: { r: 2, c: 8 } },
      { s: { r: 1, c: 9 }, e: { r: 1, c: 10 } },
      { s: { r: 2, c: 9 }, e: { r: 2, c: 10 } },
    ];
    XLSX.utils.book_append_sheet(wb, sheet, 'MultiBatch3Row');
    const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

    const ds = sqliteEngine.importUploadedFile('multi_batch_identical_names.xlsx', buffer);
    expect(ds.rowCount).toBe(3);

    const { rows } = sqliteEngine.getAnalysisRows(ds.id);
    const analysis = analyzeResultDataset(ds, rows);
    expect(analysis.hasMultiSchemeBatches).toBe(true);
    expect(analysis.batchSummaries.map((b) => b.batchKey)).toEqual(['24', '23', '20']);

    // Each batch keeps its own subjects even though 24CS41, 23CS41, and 20CS41 have identical names
    const b24 = createBatchScopedAnalysis(analysis, '24');
    const b23 = createBatchScopedAnalysis(analysis, '23');
    const b20 = createBatchScopedAnalysis(analysis, '20');
    expect(b24.subjectSummaries.map((s) => s.code)).toEqual(['24CS41', '24CS42', '24CS43']);
    expect(b23.subjectSummaries.map((s) => s.code)).toEqual(['23CS41']);
    expect(b20.subjectSummaries.map((s) => s.code)).toEqual(['20CS41']);
    expect(b24.subjectSummaries[1].name).toBe('Operating Systems');
    expect(b24.subjectSummaries[2].credits).toBe(4);
    expect(b24.subjectSummaries[2].name).toBe('24CS43');
    expect(b24.overview.semesterCreditPassPct).toBe(100);
    expect(b23.overview.semesterCreditPassPct).toBe(100);
    expect(b20.overview.semesterCreditPassPct).toBe(0);

    // Load exported Excel back with ExcelJS to confirm exact 18-column alignment and centered styling
    const excelBytes = await createAnalysisExcelBuffer(analysis);
    const loadedWb = new ExcelJS.Workbook();
    await loadedWb.xlsx.load(
      excelBytes.buffer.slice(excelBytes.byteOffset, excelBytes.byteOffset + excelBytes.byteLength) as ArrayBuffer
    );
    const ws1 = loadedWb.getWorksheet('Result Summary')!;
    expect(ws1).toBeTruthy();

    let found24Banner = false;
    let found24CS41Row = false;
    let foundHeaderRow = false;

    ws1.eachRow((row) => {
      const col1 = String(row.getCell(1).value ?? '');
      if (col1.startsWith('24 Batch')) found24Banner = true;
      if (col1 === 'Subject') {
        foundHeaderRow = true;
        expect(row.getCell(2).value).toBe('O');
        expect(row.getCell(10).value).toBe('F');
        expect(row.getCell(16).value).toBe('NCP');
        expect(row.getCell(17).value).toBe('NCA');
        expect(row.getCell(18).value).toBe('Pass %');
        expect(row.getCell(2).alignment?.horizontal).toBe('center');
        expect(row.getCell(16).alignment?.horizontal).toBe('center');
        expect(row.getCell(18).alignment?.horizontal).toBe('right');
      }
      if (col1.startsWith('24CS41 -')) {
        found24CS41Row = true;
        // 'O' count = 1 in column B (col 2), centered; NCP = 1 in col 16, NCA = 1 in col 17, Pass % = '100%' in col 18
        expect(row.getCell(2).value).toBe(1);
        expect(row.getCell(2).alignment?.horizontal).toBe('center');
        expect(row.getCell(3).value).toBe(0);
        expect(row.getCell(16).value).toBe(1);
        expect(row.getCell(17).value).toBe(1);
        expect(row.getCell(18).value).toBe('100%');
        expect(row.getCell(18).alignment?.horizontal).toBe('right');
      }
    });

    expect(found24Banner).toBe(true);
    expect(foundHeaderRow).toBe(true);
    expect(found24CS41Row).toBe(true);
  });
});

