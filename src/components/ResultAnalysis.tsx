import { Fragment, useEffect, useMemo, useState } from 'react';
import {
  ArrowUpDown,
  BarChart3,
  ChevronDown,
  ChevronRight,
  FileSpreadsheet,
  FileText,
  Printer,
  Search,
  SlidersHorizontal,
  Table2,
  BookOpen,
} from 'lucide-react';
import type { DatasetMetadata } from '../types/text2sql';
import {
  analyzeResultDataset,
  createBatchScopedAnalysis,
  exportAnalysisExcel,
  exportAnalysisPdf,
  exportAnalysisWord,
  GRADING_SYSTEM_LEGEND,
  SUBJECT_MATRIX_GRADES,
  type AnalyzedStudentRow,
  type GradeOutcome,
  type StudentSubjectCell,
} from '../utils/resultAnalysis';

interface ResultAnalysisProps {
  dataset: DatasetMetadata | null;
  allDatasets: DatasetMetadata[];
  onSelectDataset: (datasetId: string) => void;
}

type StatusFilter = 'all' | 'all_clear' | 'has_fail' | 'has_ne' | 'lateral' | 'backlog';
type SortKey = 'sl_asc' | 'sgpa_desc' | 'cgpa_desc' | 'credits_desc' | 'name_asc';
type AdditionalTab = 'charts' | 'students' | 'scale';

function outcomeColor(outcome: GradeOutcome): string {
  switch (outcome) {
    case 'pass':
      return 'text-emerald-700';
    case 'fail':
      return 'text-rose-700';
    case 'withheld':
      return 'text-purple-700';
    case 'withdrawn':
      return 'text-slate-500';
    case 'ne':
      return 'text-amber-700';
    case 'dx':
      return 'text-orange-700';
    case 'absent':
      return 'text-slate-400';
  }
}

function gradeBarFill(symbol: string): string {
  switch (symbol) {
    case 'O':
      return 'bg-emerald-600';
    case 'A+':
    case 'A':
      return 'bg-teal-600';
    case 'B+':
    case 'B':
      return 'bg-blue-600';
    case 'C':
      return 'bg-sky-600';
    case 'D':
    case 'E':
      return 'bg-indigo-500';
    case 'P':
      return 'bg-green-600';
    case 'F':
      return 'bg-rose-600';
    case 'X':
      return 'bg-purple-600';
    case 'W':
      return 'bg-slate-400';
    case 'NE':
      return 'bg-amber-500';
    case 'DX':
      return 'bg-orange-500';
    default:
      return 'bg-slate-300';
  }
}

function SubjectCellText({ cell }: { cell: StudentSubjectCell }) {
  const { interpretation, gradePoints } = cell;
  if (interpretation.outcome === 'absent') {
    return (
      <span
        title={`${cell.subjectName} (${cell.credits} Cr): Not Appeared / Absent`}
        className="font-mono text-xs text-slate-400"
      >
        NA
      </span>
    );
  }
  return (
    <div
      title={`${cell.subjectName} (${cell.credits} Cr): ${interpretation.meaning}${
        gradePoints !== null ? ` · Grade Points: ${gradePoints}` : ''
      }`}
      className="inline-flex items-baseline gap-1.5 font-mono tabular-nums whitespace-nowrap"
    >
      <span className={`font-semibold ${outcomeColor(interpretation.outcome)}`}>
        {interpretation.label}
      </span>
      {gradePoints !== null && (
        <span className="text-[11px] text-slate-400">{gradePoints}</span>
      )}
    </div>
  );
}

export function ResultAnalysis({
  dataset,
  allDatasets,
  onSelectDataset,
}: ResultAnalysisProps) {
  const [rows, setRows] = useState<Array<Record<string, string | number | null>>>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [exportingWord, setExportingWord] = useState(false);
  const [exportingExcel, setExportingExcel] = useState(false);

  // Batch scope selector (All Batches, 24 Batch, 20 Batch, etc.)
  const [selectedBatch, setSelectedBatch] = useState<string>('ALL');

  // Main Subject Matrix controls
  const [includeAuditInMatrix, setIncludeAuditInMatrix] = useState(false);
  const [subjectSortByPass, setSubjectSortByPass] = useState<'code' | 'pass_asc' | 'pass_desc'>('code');

  // Additional Info drawer state
  const [additionalOpen, setAdditionalOpen] = useState(false);
  const [additionalTab, setAdditionalTab] = useState<AdditionalTab>('charts');

  // Charts & visualizations controls
  const [creditViewMode, setCreditViewMode] = useState<'earned' | 'required'>('earned');
  const [selectedGradeSubject, setSelectedGradeSubject] = useState<string>('ALL_CORE');

  // Student-wise table controls
  const [searchTerm, setSearchTerm] = useState('');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [sortKey, setSortKey] = useState<SortKey>('sl_asc');
  const [showAuditColumns, setShowAuditColumns] = useState(false);
  const [pageSize, setPageSize] = useState<number>(25);
  const [pageIndex, setPageIndex] = useState<number>(0);

  useEffect(() => {
    if (!dataset) return;
    let cancelled = false;
    setLoading(true);
    setError(null);
    setPageIndex(0);
    setSelectedBatch('ALL');
    setSelectedGradeSubject('ALL_CORE');

    fetch(`/api/datasets/${encodeURIComponent(dataset.id)}/rows`)
      .then(async (res) => {
        if (!res.ok) throw new Error(await res.text());
        return res.json();
      })
      .then((data) => {
        if (cancelled) return;
        setRows(data.rows ?? []);
      })
      .catch((err) => {
        if (!cancelled) setError(err instanceof Error ? err.message : String(err));
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [dataset?.id]);

  const rawAnalysis = useMemo(() => {
    if (!dataset) return null;
    return analyzeResultDataset(dataset, rows);
  }, [dataset, rows]);

  const analysis = useMemo(() => {
    if (!rawAnalysis || !rawAnalysis.isSupported) return rawAnalysis;
    if (selectedBatch === 'ALL') return rawAnalysis;
    return createBatchScopedAnalysis(rawAnalysis, selectedBatch);
  }, [rawAnalysis, selectedBatch]);

  const visibleSubjectsInTable = useMemo(() => {
    if (!analysis) return [];
    return showAuditColumns
      ? analysis.subjects
      : analysis.subjects.filter((s) => s.isCore);
  }, [analysis, showAuditColumns]);

  const sortedSubjectSummaries = useMemo(() => {
    if (!analysis) return [];
    const base = includeAuditInMatrix
      ? analysis.subjectSummaries
      : analysis.subjectSummaries.filter((s) => s.isCore);
    const copy = [...base];
    if (subjectSortByPass === 'pass_desc') {
      copy.sort((a, b) => b.passPctOfAppeared - a.passPctOfAppeared);
    } else if (subjectSortByPass === 'pass_asc') {
      copy.sort((a, b) => a.passPctOfAppeared - b.passPctOfAppeared);
    }
    return copy;
  }, [analysis, includeAuditInMatrix, subjectSortByPass]);

  const batchScopedSections = useMemo(() => {
    if (!rawAnalysis || !rawAnalysis.isSupported || rawAnalysis.batchSummaries.length <= 1) return [];
    return rawAnalysis.batchSummaries
      .map((meta) => {
        const scoped = createBatchScopedAnalysis(rawAnalysis, meta.batchKey);
        const base = includeAuditInMatrix
          ? scoped.subjectSummaries
          : scoped.subjectSummaries.filter((s) => s.isCore);
        const subjects = [...base];
        if (subjectSortByPass === 'pass_desc') {
          subjects.sort((a, b) => b.passPctOfAppeared - a.passPctOfAppeared);
        } else if (subjectSortByPass === 'pass_asc') {
          subjects.sort((a, b) => a.passPctOfAppeared - b.passPctOfAppeared);
        }
        return { meta, scoped, subjects };
      })
      .filter((sec) => sec.subjects.length > 0);
  }, [rawAnalysis, includeAuditInMatrix, subjectSortByPass]);

  const activeGradeBreakdown = useMemo(() => {
    if (!analysis || !analysis.isSupported) return [];
    const counts =
      selectedGradeSubject === 'ALL_CORE'
        ? analysis.overallCoreGradeCounts
        : analysis.subjectSummaries.find((s) => s.code === selectedGradeSubject)?.gradeCounts ??
          analysis.overallCoreGradeCounts;
    const total = SUBJECT_MATRIX_GRADES.reduce((acc, g) => acc + (counts[g] ?? 0), 0);

    return SUBJECT_MATRIX_GRADES.map((sym) => {
      const count = counts[sym] ?? 0;
      return {
        symbol: sym,
        label: sym === 'O' && analysis.hasSGrades ? 'O/S' : sym,
        count,
        pct: total > 0 ? Number(((count / total) * 100).toFixed(1)) : 0,
      };
    });
  }, [analysis, selectedGradeSubject]);

  const filteredAndSortedStudents = useMemo(() => {
    if (!analysis) return [];
    const q = searchTerm.trim().toLowerCase();
    const filtered = analysis.students.filter((stu) => {
      if (q && !stu.usn.toLowerCase().includes(q) && !stu.name.toLowerCase().includes(q)) {
        return false;
      }
      if (statusFilter === 'all_clear') return stu.overallStatus === 'All Clear';
      if (statusFilter === 'has_fail') return stu.failedCount > 0;
      if (statusFilter === 'has_ne') return stu.neCount > 0;
      if (statusFilter === 'lateral') return stu.batchType === 'Lateral (-T)';
      if (statusFilter === 'backlog') return stu.batchType === 'Backlog';
      return true;
    });

    const sorted = [...filtered];
    sorted.sort((a: AnalyzedStudentRow, b: AnalyzedStudentRow) => {
      switch (sortKey) {
        case 'sgpa_desc':
          return (b.sgpa ?? -1) - (a.sgpa ?? -1) || (b.cgpa ?? -1) - (a.cgpa ?? -1);
        case 'cgpa_desc':
          return (b.cgpa ?? -1) - (a.cgpa ?? -1) || (b.sgpa ?? -1) - (a.sgpa ?? -1);
        case 'credits_desc':
          return b.creditsEarned - a.creditsEarned || (b.sgpa ?? -1) - (a.sgpa ?? -1);
        case 'name_asc':
          return a.name.localeCompare(b.name);
        case 'sl_asc':
        default:
          return a.slNo - b.slNo;
      }
    });
    return sorted;
  }, [analysis, searchTerm, statusFilter, sortKey]);

  const paginatedStudents = useMemo(() => {
    if (pageSize >= filteredAndSortedStudents.length) return filteredAndSortedStudents;
    const start = pageIndex * pageSize;
    return filteredAndSortedStudents.slice(start, start + pageSize);
  }, [filteredAndSortedStudents, pageIndex, pageSize]);

  const totalPages = Math.max(1, Math.ceil(filteredAndSortedStudents.length / pageSize));

  const topPerformers = useMemo(() => {
    if (!analysis) return [];
    const minReq = Math.min(18, analysis.overview.standardSemCredits);
    return [...analysis.students]
      .filter((s) => s.sgpa !== null && s.creditsRequired >= minReq)
      .sort((a, b) => (b.sgpa ?? 0) - (a.sgpa ?? 0) || (b.cgpa ?? 0) - (a.cgpa ?? 0))
      .slice(0, 5);
  }, [analysis]);

  const msritDataset = allDatasets.find((d) => d.id === 'msrit_cse_sem3_results_2022');

  if (!dataset) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 text-center text-sm text-slate-500">
        Select a student grade report dataset from the sidebar to generate result analysis and exports.
      </div>
    );
  }

  if (loading) {
    return (
      <div className="space-y-6">
        <div className="h-20 bg-white border border-slate-200 rounded-lg animate-pulse" />
        <div className="h-32 bg-white border border-slate-200 rounded-lg animate-pulse" />
        <div className="h-80 bg-white border border-slate-200 rounded-lg animate-pulse" />
      </div>
    );
  }

  if (error) {
    return (
      <div className="bg-rose-50 border border-rose-200 rounded-lg p-6 text-sm text-rose-800">
        Failed to compute result analysis: {error}
      </div>
    );
  }

  if (!analysis || !analysis.isSupported) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 max-w-2xl mx-auto text-center space-y-4">
        <h2 className="text-lg font-semibold text-slate-900">
          Subject-Wise Result Analysis Unavailable for &ldquo;{dataset.name}&rdquo;
        </h2>
        <p className="text-sm text-slate-600 leading-relaxed">
          {analysis?.unsupportedReason ??
            'Select a dataset containing subject grade columns, credit metrics, and student identifiers.'}
        </p>
        {msritDataset && (
          <button
            type="button"
            onClick={() => onSelectDataset(msritDataset.id)}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-blue-600 rounded-md hover:bg-blue-700 transition-colors cursor-pointer"
          >
            Analyze MSRIT CSE Sem-3 Grade Report (2022)
          </button>
        )}
      </div>
    );
  }

  const { overview } = analysis;
  const auditSubjectsCount = analysis.subjects.filter((s) => !s.isCore).length;
  const coreSubjectsCount = analysis.subjects.filter((s) => s.isCore).length;
  const activeCreditBuckets =
    creditViewMode === 'earned' ? analysis.creditBuckets : analysis.requiredCreditBuckets;
  const maxCreditBucketCount = Math.max(...activeCreditBuckets.map((b) => b.count), 1);
  const maxGradeCountInChart = Math.max(...activeGradeBreakdown.map((g) => g.count), 1);
  const maxSgpaBandCount = Math.max(...analysis.sgpaBands.map((b) => b.count), 1);

  const exportOptions = {
    includeAuditSubjects: includeAuditInMatrix || showAuditColumns,
    creditViewMode,
    selectedGradeSubject,
    subjectSortByPass,
  };

  const handleWordDownload = async () => {
    setExportingWord(true);
    try {
      await exportAnalysisWord(analysis, exportOptions);
    } finally {
      setExportingWord(false);
    }
  };

  const handleExcelDownload = async () => {
    setExportingExcel(true);
    try {
      await exportAnalysisExcel(analysis, exportOptions);
    } finally {
      setExportingExcel(false);
    }
  };

  const hasMultipleBatches = (rawAnalysis?.batchSummaries.length ?? 0) > 1;
  const isAllBatchesMultiMode = hasMultipleBatches && selectedBatch === 'ALL' && batchScopedSections.length > 1;

  return (
    <div className="space-y-6">
      {/* Header & Download Actions (Word, Excel, PDF) */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
        <div className="flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
          <div>
            <h1 className="text-xl font-semibold text-slate-900">
              {analysis.activeBatchLabel
                ? `Semester Result Analysis — ${analysis.activeBatchLabel}`
                : 'Semester Result Analysis'}
            </h1>
            <p className="text-xs text-slate-500 mt-1">
              <span className="font-medium text-slate-800">{analysis.datasetName}</span>
              <span className="mx-1.5" aria-hidden="true">·</span>
              <span className="tabular-nums">{overview.totalStudents} students</span>
              <span className="mx-1.5" aria-hidden="true">·</span>
              <span className="tabular-nums">{overview.standardSemCredits} credits per semester</span>
              <span className="mx-1.5" aria-hidden="true">·</span>
              <span className="tabular-nums">{coreSubjectsCount} core &amp; lab subjects</span>
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={exportingWord}
              onClick={handleWordDownload}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-white bg-blue-600 rounded-md hover:bg-blue-700 disabled:opacity-60 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FileText className="w-3.5 h-3.5" />
              <span>{exportingWord ? 'Preparing Word...' : 'Download Word (.docx)'}</span>
            </button>

            <button
              type="button"
              disabled={exportingExcel}
              onClick={handleExcelDownload}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-white bg-emerald-700 rounded-md hover:bg-emerald-800 disabled:opacity-60 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>{exportingExcel ? 'Preparing Excel...' : 'Download Excel (.xlsx)'}</span>
            </button>

            <button
              type="button"
              onClick={() => exportAnalysisPdf(analysis, exportOptions)}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>PDF</span>
            </button>
          </div>
        </div>

        {hasMultipleBatches && rawAnalysis && (
          <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center gap-2">
            <span className="text-[11px] font-medium text-slate-500 mr-1">Scheme / Batch:</span>
            <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-md">
              <button
                type="button"
                onClick={() => {
                  setSelectedBatch('ALL');
                  setSelectedGradeSubject('ALL_CORE');
                  setPageIndex(0);
                }}
                className={`px-3 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                  selectedBatch === 'ALL'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                All Batches ({rawAnalysis.overview.totalStudents})
              </button>
              {rawAnalysis.batchSummaries.map((b) => (
                <button
                  key={b.batchKey}
                  type="button"
                  onClick={() => {
                    setSelectedBatch(b.batchKey);
                    setSelectedGradeSubject('ALL_CORE');
                    setPageIndex(0);
                  }}
                  className={`px-3 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                    selectedBatch === b.batchKey
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {b.batchLabel} ({b.studentCount} · {b.coreSubjectCount || b.subjectCount} subj)
                </button>
              ))}
            </div>
          </div>
        )}
      </div>

      {/* Overall Semester Pass Percentage (Credits Registered & Acquired) */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 lg:p-6">
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-center">
          <div className="lg:col-span-5 space-y-2.5 lg:pr-6 lg:border-r lg:border-slate-200">
            <div className="text-xs font-medium text-slate-600">
              Overall Semester Pass Percentage
            </div>
            <div className="flex items-baseline gap-3">
              <span className="text-4xl font-bold text-slate-900 font-mono tabular-nums tracking-tight">
                {overview.semesterCreditPassPct}%
              </span>
              <span className="text-xs font-medium text-emerald-700">
                Credits Acquired / Registered
              </span>
            </div>
            <p className="text-xs text-slate-600 font-mono tabular-nums">
              {overview.totalCreditsAcquired.toLocaleString()} credits acquired out of{' '}
              {overview.totalCreditsRegistered.toLocaleString()} registered credits
            </p>
            <div className="w-full h-2.5 bg-slate-100 rounded overflow-hidden pt-0">
              <div
                className="h-full bg-emerald-600 rounded-r transition-all"
                style={{ width: `${Math.min(100, Math.max(2, overview.semesterCreditPassPct))}%` }}
              />
            </div>
          </div>

          <div className="lg:col-span-7 grid grid-cols-1 sm:grid-cols-3 gap-5">
            <div className="space-y-1">
              <div className="text-xs font-medium text-slate-500">Full-Credit Student Pass %</div>
              <div className="text-2xl font-semibold text-emerald-700 font-mono tabular-nums">
                {overview.semesterStudentPassPct}%
              </div>
              <div className="text-[11px] text-slate-500 tabular-nums">
                {overview.fullPassStudentsCount} / {overview.registeredStudentsCount} cleared all registered Cr
              </div>
            </div>

            <div className="space-y-1">
              <div className="text-xs font-medium text-slate-500">Credits Per Student</div>
              <div className="text-2xl font-semibold text-slate-900 font-mono tabular-nums">
                {overview.avgCreditsEarned}{' '}
                <span className="text-sm font-normal text-slate-500">/ {overview.avgCreditsRequired}</span>
              </div>
              <div className="text-[11px] text-slate-500 tabular-nums">
                Standard semester load: {overview.standardSemCredits} Cr
              </div>
            </div>

            <div className="space-y-1">
              <div className="text-xs font-medium text-slate-500">Mean SGPA &amp; CGPA</div>
              <div className="text-2xl font-semibold text-slate-900 font-mono tabular-nums">
                {overview.avgSgpa.toFixed(2)}{' '}
                <span className="text-sm font-normal text-slate-500">SGPA</span>
              </div>
              <div className="text-[11px] text-slate-500 tabular-nums">
                Mean CGPA: {overview.avgCgpa.toFixed(2)} · Top: {overview.highestSgpa.toFixed(2)}
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* Batch-Wise Overall Summary Table (when multiple course batches exist and All Batches is selected) */}
      {hasMultipleBatches && selectedBatch === 'ALL' && rawAnalysis && (
        <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-semibold text-slate-900">
                Batch-Wise Overall Summary
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Subjects and student credit outcomes grouped by course scheme batch (select any row to isolate that batch).
              </p>
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-[11px] text-slate-600">
                <tr>
                  <th className="py-2.5 pl-5 pr-3 font-semibold text-slate-800">Batch</th>
                  <th className="py-2.5 px-3 font-semibold text-center text-slate-800">Subjects</th>
                  <th className="py-2.5 px-3 font-semibold text-center text-slate-800">Students</th>
                  <th className="py-2.5 px-3 font-semibold text-right text-slate-800">Credits Reg.</th>
                  <th className="py-2.5 px-3 font-semibold text-right text-slate-800">Credits Acq.</th>
                  <th className="py-2.5 px-3 font-semibold text-right text-emerald-800">Overall Pass %</th>
                  <th className="py-2.5 px-3 font-semibold text-right text-slate-800">Student Pass %</th>
                  <th className="py-2.5 pl-3 pr-5 font-semibold text-right text-slate-800">Mean SGPA</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {rawAnalysis.batchSummaries.map((b) => (
                  <tr
                    key={b.batchKey}
                    onClick={() => {
                      setSelectedBatch(b.batchKey);
                      setSelectedGradeSubject('ALL_CORE');
                      setPageIndex(0);
                    }}
                    className="hover:bg-blue-50/50 cursor-pointer transition-colors"
                  >
                    <td className="py-2.5 pl-5 pr-3 font-semibold text-slate-900">{b.batchLabel}</td>
                    <td className="py-2.5 px-3 text-center font-mono tabular-nums text-slate-700">
                      {b.coreSubjectCount || b.subjectCount}
                    </td>
                    <td className="py-2.5 px-3 text-center font-mono tabular-nums text-slate-700">
                      {b.studentCount}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-600">
                      {b.totalCreditsRegistered.toLocaleString()}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-900 font-medium">
                      {b.totalCreditsAcquired.toLocaleString()}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono tabular-nums font-semibold text-emerald-700">
                      {b.semesterCreditPassPct}%
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono tabular-nums text-slate-700">
                      {b.semesterStudentPassPct}%
                    </td>
                    <td className="py-2.5 pl-3 pr-5 text-right font-mono tabular-nums text-slate-800">
                      {b.avgSgpa.toFixed(2)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* Subject-Wise Grade Counts, NCP, NCA & Pass % Tables (Grouped Batch-Wise when multiple batches exist) */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="p-5 border-b border-slate-200 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              {isAllBatchesMultiMode
                ? 'Batch-Wise Subject Grade Counts, NCP, NCA & Pass Percentage'
                : 'Subject-Wise Grade Counts, NCP, NCA & Pass Percentage'}
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Grades O through P (passed = NCP), F (Fail), X (Withheld), W (Withdrawn), NE (Not Eligible), DX, NCA (Appeared), and Pass % (NCP / NCA).
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {auditSubjectsCount > 0 && (
              <button
                type="button"
                onClick={() => setIncludeAuditInMatrix((v) => !v)}
                className={`px-2.5 py-1.5 text-xs font-medium rounded border transition-colors whitespace-nowrap cursor-pointer ${
                  includeAuditInMatrix
                    ? 'bg-slate-900 text-white border-slate-900'
                    : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                }`}
              >
                {includeAuditInMatrix
                  ? `All ${analysis.subjects.length} Courses`
                  : `Core & Labs (${coreSubjectsCount})`}
              </button>
            )}
            <button
              type="button"
              onClick={() =>
                setSubjectSortByPass((prev) =>
                  prev === 'code' ? 'pass_desc' : prev === 'pass_desc' ? 'pass_asc' : 'code'
                )
              }
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded transition-colors whitespace-nowrap cursor-pointer"
            >
              <ArrowUpDown className="w-3.5 h-3.5" />
              <span>
                {subjectSortByPass === 'code'
                  ? 'Subject Order'
                  : subjectSortByPass === 'pass_desc'
                  ? 'Highest Pass %'
                  : 'Lowest Pass %'}
              </span>
            </button>
          </div>
        </div>

        {(isAllBatchesMultiMode
          ? batchScopedSections.map((sec) => ({
              key: sec.meta.batchKey,
              meta: sec.meta,
              items: sec.subjects,
            }))
          : [{ key: selectedBatch || 'SINGLE', meta: null, items: sortedSubjectSummaries }]
        ).map((group, groupIdx) => (
          <div key={group.key} className={groupIdx > 0 ? 'border-t-4 border-slate-200' : ''}>
            {group.meta && (
              <div className="px-5 py-3 bg-slate-100/90 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-baseline gap-2.5">
                  <span className="text-sm font-semibold text-slate-900">{group.meta.batchLabel}</span>
                  <span className="text-xs text-slate-500 tabular-nums">
                    {group.items.length} subject{group.items.length === 1 ? '' : 's'} · {group.meta.studentCount} students
                  </span>
                </div>
                <div className="flex flex-wrap items-center gap-4 text-xs">
                  <span className="font-mono tabular-nums text-slate-700">
                    Credits: <strong className="text-slate-900">{group.meta.totalCreditsAcquired.toLocaleString()}</strong> /{' '}
                    {group.meta.totalCreditsRegistered.toLocaleString()}
                  </span>
                  <span className="font-mono tabular-nums font-semibold text-emerald-700">
                    Batch Pass %: {group.meta.semesterCreditPassPct}%
                  </span>
                  <span className="font-mono tabular-nums text-slate-600 hidden sm:inline">
                    Mean SGPA: {group.meta.avgSgpa.toFixed(2)}
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedBatch(group.meta!.batchKey);
                      setSelectedGradeSubject('ALL_CORE');
                      setPageIndex(0);
                    }}
                    className="px-2.5 py-1 text-[11px] font-medium text-blue-700 bg-white border border-blue-200 rounded hover:bg-blue-50 transition-colors cursor-pointer"
                  >
                    Isolate {group.meta.batchLabel}
                  </button>
                </div>
              </div>
            )}

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-50 border-b border-slate-200 text-[11px] text-slate-600">
                  <tr>
                    <th className="py-3 pl-5 pr-3 font-semibold text-slate-800 whitespace-nowrap sticky left-0 bg-slate-50 border-r border-slate-200 min-w-[210px]">
                      Subject
                    </th>
                    {SUBJECT_MATRIX_GRADES.map((g) => (
                      <th
                        key={g}
                        className={`py-3 px-2 font-semibold text-center whitespace-nowrap font-mono ${
                          g === 'F'
                            ? 'text-rose-700'
                            : g === 'X'
                            ? 'text-purple-700'
                            : g === 'W'
                            ? 'text-slate-500'
                            : g === 'NE'
                            ? 'text-amber-700'
                            : g === 'DX'
                            ? 'text-orange-700'
                            : 'text-slate-800'
                        }`}
                        title={
                          g === 'O' && analysis.hasSGrades
                            ? 'Outstanding (O / legacy S)'
                            : g === 'P'
                            ? 'Pass / Cleared Audit Course (Included in NCP)'
                            : g === 'X'
                            ? 'Result Withheld (Included in NCA)'
                            : g === 'W'
                            ? 'Withdrawn'
                            : g === 'NE'
                            ? 'Not Eligible'
                            : g === 'DX'
                            ? 'Attendance Shortage / Dropped (DX)'
                            : undefined
                        }
                      >
                        {g === 'O' && analysis.hasSGrades ? 'O (S)' : g}
                      </th>
                    ))}
                    <th
                      className="py-3 px-2.5 font-semibold text-center text-emerald-800 whitespace-nowrap font-mono border-l border-slate-200"
                      title="No. of Candidates Passed (O, A+, A, B+, B, C, D, E, P)"
                    >
                      NCP
                    </th>
                    <th
                      className="py-3 px-2.5 font-semibold text-center text-slate-800 whitespace-nowrap font-mono"
                      title="No. of Candidates Appeared (NCP + F + X)"
                    >
                      NCA
                    </th>
                    <th
                      className="py-3 pl-3 pr-5 font-semibold text-right text-slate-900 whitespace-nowrap border-l border-slate-200"
                      title="Subject-Wise Pass Percentage = NCP / NCA × 100"
                    >
                      Pass %
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {group.items.map((subj) => (
                    <Fragment key={subj.code}>
                      <tr className="hover:bg-slate-50/70">
                        <td className="py-3 pl-5 pr-3 whitespace-nowrap sticky left-0 bg-white border-r border-slate-100">
                          <div className="flex items-baseline gap-2">
                            <span className="font-mono font-semibold text-slate-900">{subj.code}</span>
                            <span className="text-slate-700 font-medium">{subj.name}</span>
                            <span className="text-[11px] font-mono text-slate-400">({subj.credits} Cr)</span>
                          </div>
                        </td>

                        {SUBJECT_MATRIX_GRADES.map((g) => {
                          const count = subj.matrixCounts[g] ?? 0;
                          const colorClass =
                            count === 0
                              ? 'text-slate-300'
                              : g === 'F'
                              ? 'text-rose-700 font-semibold'
                              : g === 'X'
                              ? 'text-purple-700 font-semibold'
                              : g === 'W'
                              ? 'text-slate-500 font-medium'
                              : g === 'NE'
                              ? 'text-amber-700 font-semibold'
                              : g === 'DX'
                              ? 'text-orange-700 font-semibold'
                              : 'text-slate-800 font-medium';
                          return (
                            <td
                              key={g}
                              className={`py-3 px-2 text-center font-mono tabular-nums ${colorClass}`}
                            >
                              {count}
                            </td>
                          );
                        })}

                        <td
                          className="py-3 px-2.5 text-center font-mono tabular-nums font-semibold text-emerald-700 border-l border-slate-100"
                          title="No. of Candidates Passed"
                        >
                          {subj.passedCount}
                        </td>

                        <td
                          className="py-3 px-2.5 text-center font-mono tabular-nums font-semibold text-slate-800"
                          title="No. of Candidates Appeared"
                        >
                          {subj.appearedCount}
                        </td>

                        <td
                          className="py-3 pl-3 pr-5 text-right whitespace-nowrap border-l border-slate-100"
                          title={`Pass % = ${subj.passedCount} (NCP) ÷ ${subj.appearedCount} (NCA) × 100`}
                        >
                          <span
                            className={`font-mono tabular-nums font-semibold ${
                              subj.passPctOfAppeared >= 85
                                ? 'text-emerald-700'
                                : subj.passPctOfAppeared < 60
                                ? 'text-rose-700'
                                : 'text-slate-900'
                            }`}
                          >
                            {subj.passPctOfAppeared}%
                          </span>
                        </td>
                      </tr>
                    </Fragment>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        ))}

        <div className="px-5 py-3 bg-slate-50/70 border-t border-slate-200 flex flex-col gap-1 sm:flex-row sm:items-center sm:justify-between text-[11px] text-slate-500">
          <span>
            <strong className="text-slate-700">NCP</strong> = Passed (O, A+, A, B+, B, C, D, E, P) ·{' '}
            <strong className="text-slate-700">X</strong> = Withheld · <strong className="text-slate-700">W</strong> = Withdrawn ·{' '}
            <strong className="text-slate-700">NE</strong> = Not Eligible · <strong className="text-slate-700">DX</strong> = Dropped
          </span>
          <span>
            <strong className="text-slate-700">Pass %</strong> = NCP ÷ NCA (Appeared) × 100
          </span>
        </div>
      </section>

      {/* CREATIVE COLLAPSIBLE ADDITIONAL ANALYSIS & STUDENT RECORDS */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <button
          type="button"
          onClick={() => setAdditionalOpen((v) => !v)}
          className="w-full px-5 py-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between text-left hover:bg-slate-50/80 transition-colors cursor-pointer"
        >
          <div>
            <div className="text-sm font-semibold text-slate-900">
              Additional Analytics &amp; Student-Wise Details
            </div>
            <div className="text-xs text-slate-500 mt-0.5">
              Credit attainment breakdown · Grade bar charts · SGPA bands &amp; Top 5 · Complete{' '}
              <span className="tabular-nums font-medium text-slate-700">{overview.totalStudents}-student</span> marks matrix
            </div>
          </div>

          <span className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded-md self-start sm:self-auto whitespace-nowrap shrink-0">
            {additionalOpen ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
            <span>{additionalOpen ? 'Hide Additional Info' : 'View Additional Info'}</span>
          </span>
        </button>

        {additionalOpen && (
          <div className="border-t border-slate-200">
            {/* Segmented View Bar inside Additional Analysis */}
            <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => setAdditionalTab('charts')}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer ${
                  additionalTab === 'charts'
                    ? 'bg-white text-slate-900 border border-slate-200 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <BarChart3 className="w-3.5 h-3.5" />
                <span>Visualizations &amp; Top Performers</span>
              </button>
              <button
                type="button"
                onClick={() => setAdditionalTab('students')}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer ${
                  additionalTab === 'students'
                    ? 'bg-white text-slate-900 border border-slate-200 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Table2 className="w-3.5 h-3.5" />
                <span>Student-Wise Marks ({overview.totalStudents})</span>
              </button>
              <button
                type="button"
                onClick={() => setAdditionalTab('scale')}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors cursor-pointer ${
                  additionalTab === 'scale'
                    ? 'bg-white text-slate-900 border border-slate-200 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <BookOpen className="w-3.5 h-3.5" />
                <span>Grading System Scale</span>
              </button>
            </div>

            {additionalTab === 'charts' && (
              <div className="p-5 space-y-6 bg-slate-50/40">
                <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-stretch">
                  {/* Credits Distribution */}
                  <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between space-y-5">
                    <div className="space-y-4">
                      <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between">
                        <div>
                          <h3 className="text-sm font-semibold text-slate-900">
                            Student Credits Distribution
                          </h3>
                          <p className="text-xs text-slate-500 mt-0.5">
                            Per-student credits out of {overview.standardSemCredits} semester credits.
                          </p>
                        </div>

                        <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md shrink-0 self-start">
                          <button
                            type="button"
                            onClick={() => setCreditViewMode('earned')}
                            className={`px-2.5 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                              creditViewMode === 'earned'
                                ? 'bg-white text-slate-900 shadow-xs'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Acquired
                          </button>
                          <button
                            type="button"
                            onClick={() => setCreditViewMode('required')}
                            className={`px-2.5 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                              creditViewMode === 'required'
                                ? 'bg-white text-slate-900 shadow-xs'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Registered
                          </button>
                        </div>
                      </div>

                      <div className="space-y-3">
                        {activeCreditBuckets.map((bucket) => {
                          const barWidth = Math.max(2, (bucket.count / maxCreditBucketCount) * 100);
                          return (
                            <div key={bucket.label} className="space-y-1">
                              <div className="flex items-center justify-between text-xs">
                                <span className="text-slate-700">{bucket.label}</span>
                                <span className="font-mono tabular-nums text-slate-900 font-medium">
                                  {bucket.count} <span className="text-slate-400">({bucket.pct}%)</span>
                                </span>
                              </div>
                              <div className="w-full h-2.5 bg-slate-100 rounded overflow-hidden">
                                <div
                                  className={`h-full rounded-r ${
                                    creditViewMode === 'earned' ? 'bg-blue-600' : 'bg-slate-700'
                                  }`}
                                  style={{ width: `${bucket.count === 0 ? 0 : barWidth}%` }}
                                />
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>

                    <div className="pt-3 border-t border-slate-100 grid grid-cols-3 gap-4 text-xs">
                      <div>
                        <div className="text-slate-500">All Clear</div>
                        <div className="font-mono font-semibold text-emerald-700 tabular-nums mt-0.5">
                          {overview.allClearCount} ({overview.allClearPct}%)
                        </div>
                      </div>
                      <div>
                        <div className="text-slate-500">With Fail (F)</div>
                        <div className="font-mono font-semibold text-rose-700 tabular-nums mt-0.5">
                          {overview.studentsWithFCount} students
                        </div>
                      </div>
                      <div>
                        <div className="text-slate-500">With NE</div>
                        <div className="font-mono font-semibold text-amber-700 tabular-nums mt-0.5">
                          {overview.studentsWithNeCount} students
                        </div>
                      </div>
                    </div>
                  </div>

                  {/* Visual Grade Distribution Chart */}
                  <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5 space-y-4">
                    <div className="space-y-3">
                      <div>
                        <h3 className="text-sm font-semibold text-slate-900">
                          Visual Grade Distribution (O through P, X, W, NE, DX)
                        </h3>
                        <p className="text-xs text-slate-500 mt-0.5">
                          Inspect letter grade counts across all core courses or isolate any single subject.
                        </p>
                      </div>

                      <div className="flex flex-wrap gap-1 p-1 bg-slate-100 rounded-md">
                        <button
                          type="button"
                          onClick={() => setSelectedGradeSubject('ALL_CORE')}
                          className={`px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                            selectedGradeSubject === 'ALL_CORE'
                              ? 'bg-white text-slate-900 shadow-xs'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          All Core ({coreSubjectsCount})
                        </button>
                        {analysis.subjects
                          .filter((s) => s.isCore)
                          .map((s) => (
                            <button
                              key={s.code}
                              type="button"
                              onClick={() => setSelectedGradeSubject(s.code)}
                              className={`px-2.5 py-1 text-xs font-mono font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                                selectedGradeSubject === s.code
                                  ? 'bg-white text-slate-900 shadow-xs'
                                  : 'text-slate-600 hover:text-slate-900'
                              }`}
                            >
                              {s.code}
                            </button>
                          ))}
                      </div>
                    </div>

                    <div className="pt-2">
                      <div className="h-48 flex items-end gap-2 sm:gap-3 border-b border-slate-200 pb-2 px-1">
                        {activeGradeBreakdown.map((item) => {
                          const heightPct =
                            item.count === 0 ? 0 : Math.max(4, (item.count / maxGradeCountInChart) * 100);
                          return (
                            <div
                              key={item.symbol}
                              className="flex-1 min-w-0 h-full flex flex-col justify-end items-center gap-1"
                            >
                              <div className="text-[11px] font-mono tabular-nums text-slate-700 font-medium text-center leading-tight">
                                <div>{item.count}</div>
                                <div className="text-[10px] text-slate-400">{item.pct}%</div>
                              </div>
                              <div className="w-full max-w-[36px] flex-1 flex items-end">
                                <div
                                  className={`w-full rounded-t transition-all ${gradeBarFill(item.symbol)}`}
                                  style={{ height: `${heightPct}%` }}
                                  title={`${item.label}: ${item.count} (${item.pct}%)`}
                                />
                              </div>
                            </div>
                          );
                        })}
                      </div>
                      <div className="flex gap-2 sm:gap-3 pt-2 px-1">
                        {activeGradeBreakdown.map((item) => (
                          <div
                            key={item.symbol}
                            className="flex-1 min-w-0 text-center text-xs font-mono font-semibold text-slate-800 truncate"
                          >
                            {item.label}
                          </div>
                        ))}
                      </div>
                    </div>
                  </div>
                </div>

                {/* SGPA Bands & Top 5 Performers */}
                <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-stretch">
                  <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                    <div>
                      <h3 className="text-sm font-semibold text-slate-900">SGPA Performance Bands</h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Student distribution across academic standing brackets.
                      </p>
                    </div>
                    <div className="space-y-2.5">
                      {analysis.sgpaBands.map((band) => {
                        const width = band.count === 0 ? 0 : Math.max(3, (band.count / maxSgpaBandCount) * 100);
                        return (
                          <div key={band.label} className="space-y-1">
                            <div className="flex items-center justify-between text-xs">
                              <span className="text-slate-700">{band.label}</span>
                              <span className="font-mono tabular-nums text-slate-900 font-medium">
                                {band.count} <span className="text-slate-400">({band.pct}%)</span>
                              </span>
                            </div>
                            <div className="w-full h-2 bg-slate-100 rounded overflow-hidden">
                              <div
                                className="h-full bg-slate-800 rounded-r"
                                style={{ width: `${width}%` }}
                              />
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>

                  <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 space-y-3">
                    <div>
                      <h3 className="text-sm font-semibold text-slate-900">Top 5 Semester Performers</h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Highest SGPA among full-load registered students.
                      </p>
                    </div>
                    {topPerformers.length === 0 ? (
                      <p className="text-xs text-slate-500 py-4">No eligible full-load records found.</p>
                    ) : (
                      <div className="divide-y divide-slate-100 text-xs">
                        {topPerformers.map((stu, idx) => (
                          <div key={stu.usn} className="py-2.5 flex items-center justify-between gap-2">
                            <div className="flex items-center gap-2 min-w-0">
                              <span className="font-mono text-slate-400 w-4 shrink-0 tabular-nums">
                                {idx + 1}.
                              </span>
                              <span className="font-mono text-slate-600 shrink-0">{stu.usn}</span>
                              <span className="text-slate-900 font-medium truncate">{stu.name}</span>
                            </div>
                            <span className="font-mono tabular-nums text-emerald-700 font-semibold whitespace-nowrap shrink-0">
                              {stu.sgpa?.toFixed(2)} SGPA
                            </span>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            )}

            {additionalTab === 'students' && (
              <div>
                <div className="p-5 border-b border-slate-200 space-y-3.5">
                  <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
                    <div>
                      <h3 className="text-sm font-semibold text-slate-900">
                        Student-Wise Marks &amp; Credit Breakdown
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Grade and Grade Points per subject. Empty cells are marked NA (Not Appeared).
                      </p>
                    </div>

                    {auditSubjectsCount > 0 && (
                      <button
                        type="button"
                        onClick={() => setShowAuditColumns((v) => !v)}
                        className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded border transition-colors whitespace-nowrap self-start cursor-pointer ${
                          showAuditColumns
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                        }`}
                      >
                        <SlidersHorizontal className="w-3.5 h-3.5" />
                        <span>
                          {showAuditColumns
                            ? `Showing All ${analysis.subjects.length} Subjects`
                            : `Include Audit & Old Courses (${auditSubjectsCount})`}
                        </span>
                      </button>
                    )}
                  </div>

                  <div className="flex flex-col gap-3 xl:flex-row xl:items-center xl:justify-between">
                    <div className="flex flex-wrap items-center gap-2">
                      <div className="relative w-full sm:w-64">
                        <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                        <input
                          type="text"
                          value={searchTerm}
                          onChange={(e) => {
                            setSearchTerm(e.target.value);
                            setPageIndex(0);
                          }}
                          placeholder="Search name or USN..."
                          className="w-full pl-9 pr-3 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-blue-600 focus:bg-white"
                        />
                      </div>

                      <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-md">
                        {(
                          [
                            ['all', 'All'],
                            ['all_clear', 'All Clear'],
                            ['has_fail', 'Has Fail (F)'],
                            ['has_ne', 'Has NE'],
                            ['lateral', 'Lateral (-T)'],
                            ['backlog', 'Backlog'],
                          ] as const
                        ).map(([key, label]) => (
                          <button
                            key={key}
                            type="button"
                            onClick={() => {
                              setStatusFilter(key);
                              setPageIndex(0);
                            }}
                            className={`px-2.5 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                              statusFilter === key
                                ? 'bg-white text-slate-900 shadow-xs'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            {label}
                          </button>
                        ))}
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center gap-2 text-xs">
                      <label className="text-slate-500" htmlFor="result-sort-select">
                        Sort:
                      </label>
                      <select
                        id="result-sort-select"
                        value={sortKey}
                        onChange={(e) => setSortKey(e.target.value as SortKey)}
                        className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-md text-slate-800 focus:outline-none focus:border-blue-600"
                      >
                        <option value="sl_asc">Sl No</option>
                        <option value="sgpa_desc">SGPA (High to Low)</option>
                        <option value="cgpa_desc">CGPA (High to Low)</option>
                        <option value="credits_desc">Credits Acquired (High to Low)</option>
                        <option value="name_asc">Name (A – Z)</option>
                      </select>

                      <select
                        aria-label="Rows per page"
                        value={pageSize}
                        onChange={(e) => {
                          setPageSize(Number(e.target.value));
                          setPageIndex(0);
                        }}
                        className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-md text-slate-800 focus:outline-none focus:border-blue-600"
                      >
                        <option value={25}>25 rows</option>
                        <option value={50}>50 rows</option>
                        <option value={500}>All ({filteredAndSortedStudents.length})</option>
                      </select>

                      <span className="text-slate-500 tabular-nums whitespace-nowrap ml-1">
                        {filteredAndSortedStudents.length} students
                      </span>
                    </div>
                  </div>
                </div>

                <div className="overflow-x-auto max-h-[560px]">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="bg-slate-50 border-b border-slate-200 sticky top-0 z-10">
                      <tr>
                        <th className="px-4 py-2.5 font-semibold text-slate-700 whitespace-nowrap bg-slate-50 sticky left-0 z-20 border-r border-slate-200">
                          Student
                        </th>
                        {visibleSubjectsInTable.map((subj) => (
                          <th
                            key={subj.code}
                            className="px-3 py-2.5 font-medium text-slate-700 whitespace-nowrap"
                          >
                            <div className="font-mono font-semibold text-slate-900">{subj.code}</div>
                            <div className="text-[10px] text-slate-500 font-normal">
                              {subj.shortName} · {subj.credits} Cr
                            </div>
                          </th>
                        ))}
                        <th className="px-3 py-2.5 font-medium text-slate-700 text-right whitespace-nowrap">
                          Reg. Cr
                        </th>
                        <th className="px-3 py-2.5 font-medium text-slate-700 text-right whitespace-nowrap">
                          Acq. Cr
                        </th>
                        <th className="px-3 py-2.5 font-medium text-slate-700 text-right whitespace-nowrap">
                          SGPA
                        </th>
                        <th className="px-3 py-2.5 font-medium text-slate-700 text-right whitespace-nowrap">
                          CGPA
                        </th>
                        <th className="px-4 py-2.5 font-medium text-slate-700 whitespace-nowrap">
                          Overall
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {paginatedStudents.length === 0 ? (
                        <tr>
                          <td
                            colSpan={visibleSubjectsInTable.length + 6}
                            className="px-4 py-10 text-center text-sm text-slate-500"
                          >
                            No student records match your current search or filter.
                          </td>
                        </tr>
                      ) : (
                        paginatedStudents.map((stu) => (
                          <tr key={stu.usn} className="hover:bg-slate-50/80">
                            <td className="px-4 py-2.5 whitespace-nowrap bg-white sticky left-0 border-r border-slate-100">
                              <div className="flex items-center gap-2.5">
                                <span className="font-mono text-[11px] text-slate-400 tabular-nums w-6">
                                  {stu.slNo}
                                </span>
                                <div>
                                  <div className="font-medium text-slate-900">{stu.name}</div>
                                  <div className="font-mono text-[11px] text-slate-500">
                                    {stu.usn}
                                    {stu.batchType !== 'Regular' ? ` · ${stu.batchType}` : ''}
                                  </div>
                                </div>
                              </div>
                            </td>

                            {visibleSubjectsInTable.map((subj) => (
                              <td key={subj.code} className="px-3 py-2.5 whitespace-nowrap">
                                <SubjectCellText cell={stu.subjects[subj.code]} />
                              </td>
                            ))}

                            <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-500">
                              {stu.creditsRequired}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right font-semibold text-slate-900">
                              {stu.creditsEarned}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right font-semibold text-slate-900">
                              {stu.sgpa !== null ? stu.sgpa.toFixed(2) : '—'}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-700">
                              {stu.cgpa !== null ? stu.cgpa.toFixed(2) : '—'}
                            </td>
                            <td className="px-4 py-2.5 whitespace-nowrap">
                              <div
                                className={`text-xs font-medium ${
                                  stu.overallStatus === 'All Clear' || stu.overallStatus === 'Audit Only'
                                    ? 'text-emerald-700'
                                    : stu.overallStatus === 'Has Backlogs (F)'
                                    ? 'text-rose-700'
                                    : 'text-amber-700'
                                }`}
                              >
                                {stu.overallStatus}
                                {stu.failedCount > 0 ? ` (${stu.failedCount} F)` : ''}
                                {stu.neCount > 0 ? ` (${stu.neCount} NE)` : ''}
                              </div>
                              <div className="text-[11px] text-slate-500">{stu.overallStanding}</div>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>

                {totalPages > 1 && (
                  <div className="px-5 py-3 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
                    <span className="tabular-nums">
                      Page {pageIndex + 1} of {totalPages}
                    </span>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        disabled={pageIndex === 0}
                        onClick={() => setPageIndex((p) => Math.max(0, p - 1))}
                        className="px-3 py-1.5 border border-slate-200 rounded bg-white hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
                      >
                        Previous
                      </button>
                      <button
                        type="button"
                        disabled={pageIndex >= totalPages - 1}
                        onClick={() => setPageIndex((p) => Math.min(totalPages - 1, p + 1))}
                        className="px-3 py-1.5 border border-slate-200 rounded bg-white hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
                      >
                        Next
                      </button>
                    </div>
                  </div>
                )}
              </div>
            )}

            {additionalTab === 'scale' && (
              <div className="p-5 overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="text-slate-500 border-b border-slate-200">
                    <tr>
                      <th className="py-2 pr-4 font-medium">Grade</th>
                      <th className="py-2 pr-4 font-medium">Meaning</th>
                      <th className="py-2 pr-4 font-medium font-mono">Grade Points (per Credit)</th>
                      <th className="py-2 font-medium">Outcome</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {GRADING_SYSTEM_LEGEND.map((item) => (
                      <tr key={item.symbol}>
                        <td className={`py-2 pr-4 font-mono font-semibold ${outcomeColor(item.outcome)}`}>
                          {item.symbol}
                        </td>
                        <td className="py-2 pr-4 text-slate-800">{item.meaning}</td>
                        <td className="py-2 pr-4 font-mono tabular-nums text-slate-600">{item.points}</td>
                        <td className="py-2 text-slate-600">
                          {item.outcome === 'ne'
                            ? 'Not Eligible'
                            : item.outcome === 'dx'
                            ? 'Dropped (DX)'
                            : item.outcome.charAt(0).toUpperCase() + item.outcome.slice(1)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </section>
    </div>
  );
}
