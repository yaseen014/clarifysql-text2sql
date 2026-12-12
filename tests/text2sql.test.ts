import { beforeAll, describe, expect, it } from 'vitest';
import { sqliteEngine } from '../server/db/sqliteEngine';
import { retrieveDatabaseContext } from '../server/pipeline/contextRetrieval';
import type { LLMProvider, UnifiedAnalysisResult } from '../server/pipeline/geminiClient';
import { runClarificationResume, runInitialQuery } from '../server/pipeline/orchestrator';
import { validateSqlAgainstDatasetAndIntent } from '../server/pipeline/sqlValidator';
import { Packer } from 'docx';
import {
  analyzeResultDataset,
  createAnalysisExcelWorkbook,
  createAnalysisPdfDoc,
  createAnalysisWordDocument,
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

  it('computes accurate 13-column subject matrix (O..D, F, NE, NA), semester credit pass %, Word, Excel & PDF exports', async () => {
    const msrit = sqliteEngine.getDataset('msrit_cse_sem3_results_2022')!;
    const { rows } = sqliteEngine.getAnalysisRows('msrit_cse_sem3_results_2022');
    expect(rows.length).toBe(170);

    // Grading legend updated: stops at D then F (no E grade)
    expect(GRADING_SYSTEM_LEGEND.some((g) => g.symbol === 'E')).toBe(false);
    expect(SUBJECT_MATRIX_GRADES).toEqual(['O', 'A+', 'A', 'B+', 'B', 'C+', 'C', 'D', 'F', 'NE', 'NA']);

    expect(interpretGradeSymbol('O').meaning).toBe('Outstanding');
    expect(interpretGradeSymbol('S').matrixKey).toBe('O');
    expect(interpretGradeSymbol('E').matrixKey).toBe('D');
    expect(interpretGradeSymbol('F').outcome).toBe('fail');
    expect(interpretGradeSymbol('NE').outcome).toBe('ne');
    expect(interpretGradeSymbol(null).matrixKey).toBe('NA');
    expect(interpretGradeSymbol('NA').matrixKey).toBe('NA');

    const analysis = analyzeResultDataset(msrit, rows);
    expect(analysis.isSupported).toBe(true);
    expect(analysis.overview.totalStudents).toBe(170);
    expect(analysis.overview.standardSemCredits).toBe(25);
    expect(analysis.overview.totalCreditsRegistered).toBeGreaterThan(0);
    expect(analysis.overview.totalCreditsAcquired).toBeGreaterThan(0);
    expect(analysis.overview.semesterCreditPassPct).toBe(
      Number(
        ((analysis.overview.totalCreditsAcquired / analysis.overview.totalCreditsRegistered) * 100).toFixed(1)
      )
    );
    expect(analysis.overview.studentsWithFullCredits).toBe(124);

    const cs32 = analysis.subjectSummaries.find((s) => s.code === 'CS32')!;
    expect(cs32.credits).toBe(4);
    expect(cs32.passedCount).toBe(152);
    expect(cs32.failedCount).toBe(9);
    expect(cs32.neCount).toBe(2);
    expect(cs32.absentCount).toBe(7);
    expect(cs32.passPctOfAppeared).toBe(94.4);
    const matrixSum = SUBJECT_MATRIX_GRADES.reduce((s, g) => s + cs32.matrixCounts[g], 0);
    expect(matrixSum).toBe(170);

    // Sparse empty cells on Sl No 1 (1MS16CS012) safely map to NA without error
    const sl1 = analysis.students.find((s) => s.slNo === 1)!;
    expect(sl1.subjects.CS32.interpretation.matrixKey).toBe('NA');
    expect(sl1.subjects.CS35.interpretation.label).toBe('C');

    // Word (.docx) export
    const wordDoc = createAnalysisWordDocument(analysis);
    const wordBuf = await Packer.toBuffer(wordDoc);
    expect(wordBuf.subarray(0, 2).toString('utf8')).toBe('PK');

    // Excel (.xlsx) export — Subject-Wise table comes first, then pass % stats, no grading scale clutter
    const wb = createAnalysisExcelWorkbook(analysis);
    expect(wb.SheetNames).toEqual(['Result Summary', 'Additional Analytics', 'Student-Wise Marks']);
    const XLSX = await import('xlsx');
    const sheet1Aoa = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Result Summary'], { header: 1 });
    const tableHeaderIdx = sheet1Aoa.findIndex((r) => r[0] === 'Subject' && r[r.length - 1] === 'Success %');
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
    expect(analysis.overview.semesterCreditPassPct).toBe(66.7);
    expect(analysis.students[1].subjects['21CSL57'].interpretation.matrixKey).toBe('NA');
  });
});
