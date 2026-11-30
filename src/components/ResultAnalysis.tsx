import { useEffect, useMemo, useState } from 'react';
import {
  ArrowUpDown,
  ChevronDown,
  ChevronRight,
  Download,
  Search,
  SlidersHorizontal,
} from 'lucide-react';
import type { DatasetMetadata } from '../types/text2sql';
import {
  analyzeResultDataset,
  exportAnalysisPdf,
  GRADING_SYSTEM_LEGEND,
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

function outcomeColor(outcome: GradeOutcome): string {
  switch (outcome) {
    case 'pass':
      return 'text-emerald-700';
    case 'fail':
      return 'text-rose-700';
    case 'ne':
      return 'text-amber-700';
    case 'absent':
      return 'text-slate-400';
  }
}

function gradeBarFill(symbol: string): string {
  switch (symbol) {
    case 'S':
    case 'O':
      return 'bg-emerald-600';
    case 'A+':
    case 'A':
      return 'bg-teal-600';
    case 'B+':
    case 'B':
      return 'bg-blue-600';
    case 'C+':
    case 'C':
      return 'bg-sky-600';
    case 'D':
      return 'bg-indigo-500';
    case 'E':
    case 'Pass':
      return 'bg-slate-500';
    case 'F':
      return 'bg-rose-600';
    case 'NE':
      return 'bg-amber-500';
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
        Absent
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

  // Visualization interaction controls
  const [creditViewMode, setCreditViewMode] = useState<'earned' | 'required'>('earned');
  const [subjectSortByPass, setSubjectSortByPass] = useState<'code' | 'pass_asc' | 'pass_desc'>('code');
  const [includeAuditInSubjectChart, setIncludeAuditInSubjectChart] = useState(false);
  const [selectedGradeSubject, setSelectedGradeSubject] = useState<string>('ALL_CORE');
  const [legendOpen, setLegendOpen] = useState(false);

  // Table interaction controls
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

  const analysis = useMemo(() => {
    if (!dataset) return null;
    return analyzeResultDataset(dataset, rows);
  }, [dataset, rows]);

  const visibleSubjectsInTable = useMemo(() => {
    if (!analysis) return [];
    return showAuditColumns
      ? analysis.subjects
      : analysis.subjects.filter((s) => s.isCore);
  }, [analysis, showAuditColumns]);

  const sortedSubjectSummaries = useMemo(() => {
    if (!analysis) return [];
    const base = includeAuditInSubjectChart
      ? analysis.subjectSummaries
      : analysis.subjectSummaries.filter((s) => s.isCore);
    const copy = [...base];
    if (subjectSortByPass === 'pass_desc') {
      copy.sort((a, b) => b.passPctOfAppeared - a.passPctOfAppeared);
    } else if (subjectSortByPass === 'pass_asc') {
      copy.sort((a, b) => a.passPctOfAppeared - b.passPctOfAppeared);
    }
    return copy;
  }, [analysis, includeAuditInSubjectChart, subjectSortByPass]);

  const activeGradeBreakdown = useMemo(() => {
    if (!analysis || !analysis.isSupported) return [];
    const counts =
      selectedGradeSubject === 'ALL_CORE'
        ? analysis.overallCoreGradeCounts
        : analysis.subjectSummaries.find((s) => s.code === selectedGradeSubject)?.gradeCounts ??
          analysis.overallCoreGradeCounts;
    const total = Object.values(counts).reduce((a, b) => a + b, 0);
    const order =
      selectedGradeSubject === 'ALL_CORE'
        ? analysis.activeGradeOrder
        : Array.from(new Set([...analysis.activeGradeOrder, 'Pass']));

    return order
      .map((sym) => {
        const count = counts[sym] ?? 0;
        return {
          symbol: sym,
          label: sym === 'ABS' ? 'Absent' : sym,
          count,
          pct: total > 0 ? Number(((count / total) * 100).toFixed(1)) : 0,
        };
      })
      .filter((item) => item.count > 0 || ['S', 'A', 'B', 'C', 'D', 'E', 'F', 'NE'].includes(item.symbol));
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
    return [...analysis.students]
      .filter((s) => s.sgpa !== null && s.creditsRequired >= 20)
      .sort((a, b) => (b.sgpa ?? 0) - (a.sgpa ?? 0) || (b.cgpa ?? 0) - (a.cgpa ?? 0))
      .slice(0, 5);
  }, [analysis]);

  const msritDataset = allDatasets.find((d) => d.id === 'msrit_cse_sem3_results_2022');

  if (!dataset) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 text-center text-sm text-slate-500">
        Select a student grade report dataset from the sidebar to generate result analysis and visualizations.
      </div>
    );
  }

  if (loading) {
    return (
      <div className="space-y-6">
        <div className="h-16 bg-white border border-slate-200 rounded-lg animate-pulse" />
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          {Array.from({ length: 4 }).map((_, i) => (
            <div key={i} className="h-24 bg-white border border-slate-200 rounded-lg animate-pulse" />
          ))}
        </div>
        <div className="h-72 bg-white border border-slate-200 rounded-lg animate-pulse" />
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
  const activeCreditBuckets =
    creditViewMode === 'earned' ? analysis.creditBuckets : analysis.requiredCreditBuckets;
  const maxCreditBucketCount = Math.max(...activeCreditBuckets.map((b) => b.count), 1);
  const maxGradeCountInChart = Math.max(...activeGradeBreakdown.map((g) => g.count), 1);
  const maxSgpaBandCount = Math.max(...analysis.sgpaBands.map((b) => b.count), 1);

  return (
    <div className="space-y-6">
      {/* Header & PDF Download */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h1 className="text-xl font-semibold text-slate-900">
            Student Grade &amp; Credit Result Analysis
          </h1>
          <p className="text-xs text-slate-500 mt-1">
            <span className="font-medium text-slate-800">{analysis.datasetName}</span>
            <span className="mx-1.5" aria-hidden="true">·</span>
            <span className="tabular-nums">{overview.totalStudents} students</span>
            <span className="mx-1.5" aria-hidden="true">·</span>
            <span className="tabular-nums">{overview.standardSemCredits} credits per semester</span>
            <span className="mx-1.5" aria-hidden="true">·</span>
            <span className="tabular-nums">{analysis.subjects.filter((s) => s.isCore).length} core &amp; lab subjects</span>
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={() =>
              exportAnalysisPdf(analysis, {
                includeAuditSubjects: showAuditColumns,
                creditViewMode,
                selectedGradeSubject,
              })
            }
            className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-blue-600 rounded-md hover:bg-blue-700 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Download PDF Report</span>
          </button>
        </div>
      </div>

      {/* 4-Column KPI Strip */}
      <section className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <div className="text-xs font-medium text-slate-500">Total Cohort</div>
          <div className="text-2xl font-semibold text-slate-900 font-mono tabular-nums">
            {overview.totalStudents}
          </div>
          <div className="text-[11px] text-slate-500 tabular-nums">
            {overview.regularCount} Regular · {overview.lateralCount} Lateral (-T) · {overview.backlogCount} Backlog
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <div className="text-xs font-medium text-slate-500">Semester Credits (Per Student)</div>
          <div className="flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-slate-900 font-mono tabular-nums">
              {overview.standardSemCredits} Cr
            </span>
            <span className="text-xs text-slate-500 font-mono tabular-nums">
              Avg earned: {overview.avgCreditsEarned} Cr
            </span>
          </div>
          <div className="text-[11px] text-slate-500 tabular-nums">
            {overview.studentsRegisteredFullSem} registered full {overview.maxCreditsPerStudent} Cr · {overview.creditAttainmentPct}% avg attainment
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <div className="text-xs font-medium text-slate-500">Full Credit Attainment</div>
          <div className="flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-emerald-700 font-mono tabular-nums">
              {overview.studentsWithFullCredits} / {overview.totalStudents}
            </span>
            <span className="text-xs text-slate-500 font-mono tabular-nums">
              ({overview.studentsWithFullCreditsPct}%)
            </span>
          </div>
          <div className="text-[11px] text-slate-500 tabular-nums">
            {overview.studentsWithMaxSemCredits} earned all {overview.maxCreditsPerStudent} Cr · {overview.studentsWithZeroCredits} earned 0 Cr
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <div className="text-xs font-medium text-slate-500">Mean SGPA &amp; CGPA</div>
          <div className="flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-slate-900 font-mono tabular-nums">
              {overview.avgSgpa.toFixed(2)}
            </span>
            <span className="text-xs text-slate-500 font-mono tabular-nums">
              SGPA · {overview.avgCgpa.toFixed(2)} CGPA
            </span>
          </div>
          <div className="text-[11px] text-slate-500 tabular-nums">
            Top score: {overview.highestSgpa.toFixed(2)} SGPA · {overview.highestCgpa.toFixed(2)} CGPA
          </div>
        </div>
      </section>

      {/* Visualizations Row 1: Credits Breakdown + Subject-Wise Pass Rate */}
      <section className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-stretch">
        {/* Panel 1: Per-Student Credit Attainment & Required Credits (5 cols) */}
        <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between space-y-5">
          <div className="space-y-4">
            <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between">
              <div>
                <h2 className="text-sm font-semibold text-slate-900">
                  Student Credits Distribution
                </h2>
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
                  Earned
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
                  Required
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

        {/* Panel 2: Subject-Wise Pass Rate & Counts (7 cols) */}
        <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Subject-Wise Pass Rate &amp; Student Counts
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Pass percentage computed among appeared students (Pass / (Pass + Fail)).
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              {auditSubjectsCount > 0 && (
                <button
                  type="button"
                  onClick={() => setIncludeAuditInSubjectChart((v) => !v)}
                  className={`px-2.5 py-1.5 text-[11px] font-medium rounded border transition-colors whitespace-nowrap cursor-pointer ${
                    includeAuditInSubjectChart
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                  }`}
                >
                  {includeAuditInSubjectChart
                    ? `All ${analysis.subjects.length} Courses`
                    : `Core & Labs (${analysis.subjects.length - auditSubjectsCount})`}
                </button>
              )}
              <button
                type="button"
                onClick={() =>
                  setSubjectSortByPass((prev) =>
                    prev === 'code' ? 'pass_desc' : prev === 'pass_desc' ? 'pass_asc' : 'code'
                  )
                }
                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded transition-colors whitespace-nowrap cursor-pointer"
              >
                <ArrowUpDown className="w-3 h-3" />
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

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="border-b border-slate-200 text-[11px] text-slate-500">
                <tr>
                  <th className="py-2 pr-3 font-medium">Subject</th>
                  <th className="py-2 px-2 font-medium text-right">Cr</th>
                  <th className="py-2 px-3 font-medium w-36">Outcome Split</th>
                  <th className="py-2 px-2 font-medium text-right">Passed</th>
                  <th className="py-2 px-2 font-medium text-right">Fail</th>
                  <th className="py-2 px-2 font-medium text-right">NE / Abs</th>
                  <th className="py-2 pl-2 font-medium text-right">Pass %</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {sortedSubjectSummaries.map((subj) => {
                  const total = subj.totalStudents || 1;
                  const passW = (subj.passedCount / total) * 100;
                  const failW = (subj.failedCount / total) * 100;
                  const neW = (subj.neCount / total) * 100;
                  const absW = (subj.absentCount / total) * 100;

                  return (
                    <tr key={subj.code} className="hover:bg-slate-50/70">
                      <td className="py-2.5 pr-3 whitespace-nowrap">
                        <span className="font-mono font-semibold text-slate-900 mr-1.5">
                          {subj.code}
                        </span>
                        <span className="text-slate-600">{subj.shortName}</span>
                      </td>
                      <td className="py-2.5 px-2 font-mono tabular-nums text-right text-slate-500">
                        {subj.credits}
                      </td>
                      <td className="py-2.5 px-3">
                        <div className="w-full h-2 bg-slate-100 rounded overflow-hidden flex min-w-[96px]">
                          {passW > 0 && (
                            <div
                              className="bg-emerald-600 h-full"
                              style={{ width: `${passW}%` }}
                              title={`Passed: ${subj.passedCount}`}
                            />
                          )}
                          {failW > 0 && (
                            <div
                              className="bg-rose-500 h-full"
                              style={{ width: `${failW}%` }}
                              title={`Failed: ${subj.failedCount}`}
                            />
                          )}
                          {neW > 0 && (
                            <div
                              className="bg-amber-400 h-full"
                              style={{ width: `${neW}%` }}
                              title={`NE: ${subj.neCount}`}
                            />
                          )}
                          {absW > 0 && (
                            <div
                              className="bg-slate-300 h-full"
                              style={{ width: `${absW}%` }}
                              title={`Absent: ${subj.absentCount}`}
                            />
                          )}
                        </div>
                      </td>
                      <td className="py-2.5 px-2 font-mono tabular-nums text-right text-emerald-700 font-medium">
                        {subj.passedCount}
                      </td>
                      <td className="py-2.5 px-2 font-mono tabular-nums text-right text-rose-700">
                        {subj.failedCount}
                      </td>
                      <td className="py-2.5 px-2 font-mono tabular-nums text-right text-slate-500">
                        {subj.neCount + subj.absentCount}
                      </td>
                      <td className="py-2.5 pl-2 font-mono tabular-nums text-right font-semibold text-slate-900">
                        {subj.passPctOfAppeared}%
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="pt-1 flex flex-wrap items-center gap-4 text-[11px] text-slate-500">
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-xs bg-emerald-600 inline-block" /> Pass
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-xs bg-rose-500 inline-block" /> Fail (F)
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-xs bg-amber-400 inline-block" /> NE
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-xs bg-slate-300 inline-block" /> Absent
            </span>
          </div>
        </div>
      </section>

      {/* Visualizations Row 2: Grade Distribution + SGPA Bands & Top 5 */}
      <section className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-stretch">
        {/* Panel 3: Grade Distribution (7 cols) */}
        <div className="xl:col-span-7 bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <div className="space-y-3">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Grade Distribution &amp; Percentages
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Compare letter grade counts across all 8 core subjects or drill into any subject.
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
                All Core (8)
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
                    <div className="w-full max-w-[40px] flex-1 flex items-end">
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

        {/* Panel 4: SGPA Bands & Top 5 Performers (5 cols) */}
        <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between space-y-5">
          <div className="space-y-3">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">SGPA Performance Bands</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Student count across GPA brackets.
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

          {topPerformers.length > 0 && (
            <div className="pt-3 border-t border-slate-100 space-y-2">
              <div className="text-xs font-semibold text-slate-700">Top 5 Performers</div>
              <div className="divide-y divide-slate-100 text-xs">
                {topPerformers.map((stu, idx) => (
                  <div key={stu.usn} className="py-1.5 flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="font-mono text-slate-400 w-4 shrink-0 tabular-nums">
                        {idx + 1}.
                      </span>
                      <span className="font-mono text-slate-600 shrink-0">{stu.usn}</span>
                      <span className="text-slate-900 font-medium truncate">{stu.name}</span>
                    </div>
                    <span className="font-mono tabular-nums text-emerald-700 font-semibold whitespace-nowrap shrink-0">
                      {stu.sgpa?.toFixed(2)}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      </section>

      {/* Collapsible Clean Grading Scale Reference */}
      <section className="bg-white border border-slate-200 rounded-lg">
        <button
          type="button"
          onClick={() => setLegendOpen((v) => !v)}
          className="w-full px-5 py-3 flex items-center justify-between gap-4 text-left hover:bg-slate-50/70 transition-colors cursor-pointer"
        >
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <span className="font-semibold text-slate-800">Grading System Reference:</span>
            <span className="text-slate-500">
              S/O = Outstanding (10) · A+/A = Excellent (9) · B+/B = Very Good (8) · C+/C = Good (7) · D = Average (6) · E = Pass (4) · F = Fail · NE = Not Eligible · Empty = Absent
            </span>
          </div>
          <span className="inline-flex items-center gap-1 text-xs font-medium text-blue-600 shrink-0">
            {legendOpen ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
            <span>{legendOpen ? 'Hide Table' : 'Full Scale'}</span>
          </span>
        </button>

        {legendOpen && (
          <div className="px-5 pb-4 pt-2 border-t border-slate-100 overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="text-slate-500 border-b border-slate-200">
                <tr>
                  <th className="py-1.5 pr-4 font-medium">Grade</th>
                  <th className="py-1.5 pr-4 font-medium">Meaning</th>
                  <th className="py-1.5 pr-4 font-medium font-mono">Grade Points (per Credit)</th>
                  <th className="py-1.5 font-medium">Outcome</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {GRADING_SYSTEM_LEGEND.map((item) => (
                  <tr key={item.symbol}>
                    <td className={`py-1.5 pr-4 font-mono font-semibold ${outcomeColor(item.outcome)}`}>
                      {item.symbol}
                    </td>
                    <td className="py-1.5 pr-4 text-slate-800">{item.meaning}</td>
                    <td className="py-1.5 pr-4 font-mono tabular-nums text-slate-600">{item.points}</td>
                    <td className="py-1.5 text-slate-600 capitalize">{item.outcome}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>

      {/* Clean Student-Wise Marks & Credit Analyzation Table */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="p-5 border-b border-slate-200 space-y-3.5">
          <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Student-Wise Marks &amp; Credit Analyzation
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Shows Grade and Grade Points per subject (e.g., <span className="font-mono text-slate-700">S 40</span>). Empty cells are shown as Absent.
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
                <option value="sl_asc">Sl No (1 – 170)</option>
                <option value="sgpa_desc">SGPA (High to Low)</option>
                <option value="cgpa_desc">CGPA (High to Low)</option>
                <option value="credits_desc">Credits Earned (High to Low)</option>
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
                <option value={200}>All ({filteredAndSortedStudents.length})</option>
              </select>

              <span className="text-slate-500 tabular-nums whitespace-nowrap ml-1">
                {filteredAndSortedStudents.length} students
              </span>
            </div>
          </div>
        </div>

        <div className="overflow-x-auto max-h-[580px]">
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
                  Req. Cr
                </th>
                <th className="px-3 py-2.5 font-medium text-slate-700 text-right whitespace-nowrap">
                  Earned Cr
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
      </section>
    </div>
  );
}
