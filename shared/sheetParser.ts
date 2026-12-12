import * as XLSX from 'xlsx';

const HEADER_KEYWORD_REGEX =
  /^(sl\.?\s*no|sr\.?\s*no|s\.?\s*no|usn|university|roll|reg|student|name|candidate|sgpa|cgpa|gpa|credits?|crdt|result|status|semester|sem|branch|section|batch|order_id|patient_id|vehicle_id|id)$/i;

const SUBHEADER_TOKEN_MAP: Record<string, string> = {
  gr: 'Grade',
  grd: 'Grade',
  grade: 'Grade',
  gp: 'GP',
  'grade point': 'GP',
  'grade points': 'GP',
  pts: 'GP',
  points: 'GP',
  cr: 'Credits',
  crd: 'Credits',
  crdt: 'Credits',
  credits: 'Credits',
  cie: 'CIE',
  see: 'SEE',
  tot: 'Total',
  total: 'Total',
  res: 'Result',
  result: 'Result',
  status: 'Status',
};

function cellToTrimmedString(val: unknown): string {
  if (val === null || val === undefined) return '';
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  return String(val).replace(/\s+/g, ' ').trim();
}

export function normalizeUploadedCell(val: unknown): unknown {
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  return val ?? null;
}

function normalizeSubheaderToken(raw: string): string | null {
  const cleaned = raw.trim().toLowerCase().replace(/[.:()]/g, '');
  return SUBHEADER_TOKEN_MAP[cleaned] ?? null;
}

function rowNonEmptyIndices(row: unknown[]): number[] {
  const indices: number[] = [];
  for (let i = 0; i < row.length; i++) {
    if (cellToTrimmedString(row[i]) !== '') {
      indices.push(i);
    }
  }
  return indices;
}

function scoreHeaderCandidate(row: unknown[], maxCols: number): number {
  const nonEmptyIdx = rowNonEmptyIndices(row);
  if (nonEmptyIdx.length < 2) return -100;

  let keywordHits = 0;
  let subjectCodeHits = 0;
  let numericCells = 0;
  const seen = new Set<string>();

  for (const idx of nonEmptyIdx) {
    const raw = cellToTrimmedString(row[idx]);
    seen.add(raw.toLowerCase());

    if (/^-?\d+(\.\d+)?$/.test(raw)) {
      numericCells++;
      continue;
    }
    const tokens = raw.split(/[\s_/()-]+/).filter(Boolean);
    if (tokens.some((t) => HEADER_KEYWORD_REGEX.test(t))) {
      keywordHits += 3;
    }
    if (/\b(?:\d{2})?[a-z]{2,5}\d{2,4}[a-z]?\b/i.test(raw)) {
      subjectCodeHits += 2;
    }
  }

  // Penalize rows that look like data rows (lots of numbers or sparse 1-2 cell titles)
  const coverage = maxCols > 0 ? nonEmptyIdx.length / maxCols : 0;
  const uniqueRatio = seen.size / Math.max(nonEmptyIdx.length, 1);

  return (
    nonEmptyIdx.length * 1.5 +
    coverage * 12 +
    keywordHits * 4 +
    subjectCodeHits * 3 +
    uniqueRatio * 5 -
    numericCells * 4
  );
}

function buildMergeLookup(sheet: XLSX.WorkSheet): Map<string, string> {
  const map = new Map<string, string>();
  const merges = sheet['!merges'];
  if (!Array.isArray(merges)) return map;

  for (const m of merges) {
    const topLeftAddr = XLSX.utils.encode_cell({ r: m.s.r, c: m.s.c });
    const topLeftCell = sheet[topLeftAddr];
    const text = cellToTrimmedString(topLeftCell?.v);
    if (!text) continue;
    for (let r = m.s.r; r <= m.e.r; r++) {
      for (let c = m.s.c; c <= m.e.c; c++) {
        map.set(`${r}:${c}`, text);
      }
    }
  }
  return map;
}

export function extractCleanRowsFromSheet(sheet: XLSX.WorkSheet): Array<Record<string, unknown>> {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: null,
    raw: true,
  });

  if (!matrix || matrix.length === 0) return [];

  // Map original sheet row indices for !merges alignment
  const nonEmptyMatrixIndices: number[] = [];
  let maxCols = 0;
  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    if (row.length > maxCols) maxCols = row.length;
    if (rowNonEmptyIndices(row).length > 0) {
      nonEmptyMatrixIndices.push(r);
    }
  }

  if (nonEmptyMatrixIndices.length === 0) return [];

  // Scan top candidate non-empty rows to locate the true header row (skips MSRIT title banners)
  const scanLimit = Math.min(nonEmptyMatrixIndices.length, 12);
  let bestPos = 0;
  let bestScore = -Infinity;

  for (let i = 0; i < scanLimit; i++) {
    const r = nonEmptyMatrixIndices[i];
    const row = matrix[r] ?? [];
    const score = scoreHeaderCandidate(row, maxCols);
    // Keep row 0 if it already looks like a clean flat CSV/Excel header unless a later row clearly dominates
    if (i === 0) {
      bestScore = score;
      bestPos = 0;
    } else if (score > bestScore + 6) {
      bestScore = score;
      bestPos = i;
    }
  }

  const headerOrigRowIdx = nonEmptyMatrixIndices[bestPos];
  const headerRow = [...(matrix[headerOrigRowIdx] ?? [])];
  const mergeLookup = buildMergeLookup(sheet);

  // Fill merged cells horizontally in headerRow
  for (let c = 0; c < maxCols; c++) {
    if (cellToTrimmedString(headerRow[c]) === '') {
      const mergedVal = mergeLookup.get(`${headerOrigRowIdx}:${c}`);
      if (mergedVal) {
        headerRow[c] = mergedVal;
      }
    }
  }

  // Detect optional merged two-row MSRIT subheader row (e.g. CS41 | [blank] over GR | GP)
  let dataStartPos = bestPos + 1;
  let hasSubHeader = false;
  let subHeaderRow: unknown[] = [];

  if (bestPos + 1 < nonEmptyMatrixIndices.length) {
    const nextOrigRowIdx = nonEmptyMatrixIndices[bestPos + 1];
    const candidateSub = matrix[nextOrigRowIdx] ?? [];
    let subTokenCount = 0;
    for (let c = 0; c < maxCols; c++) {
      const txt = cellToTrimmedString(candidateSub[c]);
      if (txt && normalizeSubheaderToken(txt)) {
        subTokenCount++;
      }
    }
    if (subTokenCount >= 2) {
      hasSubHeader = true;
      subHeaderRow = candidateSub;
      dataStartPos = bestPos + 2;
    }
  }

  if (dataStartPos >= nonEmptyMatrixIndices.length) {
    return [];
  }

  // Forward-fill parent header across unlabeled sibling columns when a subheader specifies GR / GP / Credits
  const finalHeaders: string[] = [];
  const usedNames = new Set<string>();
  let lastParentHeader = '';

  for (let c = 0; c < maxCols; c++) {
    let top = cellToTrimmedString(headerRow[c]);
    const subRaw = hasSubHeader ? cellToTrimmedString(subHeaderRow[c]) : '';
    const subNorm = subRaw ? normalizeSubheaderToken(subRaw) ?? subRaw : '';

    if (top) {
      lastParentHeader = top;
    } else if (hasSubHeader && subNorm && lastParentHeader) {
      top = lastParentHeader;
    }

    let combined = '';
    if (top && subNorm) {
      // Avoid doubling e.g. "CS41 Grade" + "Grade"
      if (top.toLowerCase().endsWith(subNorm.toLowerCase())) {
        combined = top;
      } else {
        combined = `${top} ${subNorm}`;
      }
    } else if (top) {
      combined = top;
    } else if (subNorm) {
      combined = subNorm;
    }

    // Check if column actually has any header OR any non-empty value in data rows
    const hasDataInCol =
      combined !== '' ||
      nonEmptyMatrixIndices.slice(dataStartPos).some((r) => cellToTrimmedString(matrix[r]?.[c]) !== '');

    if (!hasDataInCol) {
      finalHeaders.push('');
      continue;
    }

    let key = combined || `Column_${c + 1}`;
    if (usedNames.has(key.toLowerCase())) {
      let suffix = 2;
      while (usedNames.has(`${key}_${suffix}`.toLowerCase())) {
        suffix++;
      }
      key = `${key}_${suffix}`;
    }
    usedNames.add(key.toLowerCase());
    finalHeaders.push(key);
  }

  const cleanRows: Array<Record<string, unknown>> = [];
  for (let i = dataStartPos; i < nonEmptyMatrixIndices.length; i++) {
    const r = nonEmptyMatrixIndices[i];
    const row = matrix[r] ?? [];
    const obj: Record<string, unknown> = {};
    let hasValue = false;

    for (let c = 0; c < finalHeaders.length; c++) {
      const key = finalHeaders[c];
      if (!key) continue;
      const val = normalizeUploadedCell(row[c]);
      if (val !== null && val !== undefined && String(val).trim() !== '') {
        hasValue = true;
      }
      obj[key] = val;
    }

    if (hasValue) {
      cleanRows.push(obj);
    }
  }

  return cleanRows;
}
