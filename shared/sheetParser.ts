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

function rowHasSubheaderTokens(row: unknown[], maxCols: number): boolean {
  let subTokenCount = 0;
  for (let c = 0; c < maxCols; c++) {
    const txt = cellToTrimmedString(row[c]);
    if (txt && normalizeSubheaderToken(txt)) {
      subTokenCount++;
    }
  }
  return subTokenCount >= 2;
}

function rowCourseCodeHits(row: unknown[], maxCols: number): number {
  let hits = 0;
  for (let c = 0; c < maxCols; c++) {
    const txt = cellToTrimmedString(row[c]);
    if (txt && /\b(?:\d{2}|[a-z]\d{2})[a-z]{1,6}\s*-?\s*\d{2,4}[a-z0-9]*\b/i.test(txt)) {
      hits++;
    }
  }
  return hits;
}

function fillMergedRow(
  rawRow: unknown[],
  origRowIdx: number,
  maxCols: number,
  mergeLookup: Map<string, string>
): string[] {
  const out: string[] = [];
  for (let c = 0; c < maxCols; c++) {
    let val = cellToTrimmedString(rawRow[c]);
    if (!val) {
      const mergedVal = mergeLookup.get(`${origRowIdx}:${c}`);
      if (mergedVal) val = mergedVal;
    }
    out.push(val);
  }
  return out;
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

  // Scan top candidate non-empty rows to locate the primary header row (skips MSRIT title banners)
  const scanLimit = Math.min(nonEmptyMatrixIndices.length, 14);
  let bestPos = 0;
  let bestScore = -Infinity;

  for (let i = 0; i < scanLimit; i++) {
    const r = nonEmptyMatrixIndices[i];
    const row = matrix[r] ?? [];
    const score = scoreHeaderCandidate(row, maxCols);
    if (i === 0) {
      bestScore = score;
      bestPos = 0;
    } else if (score > bestScore + 6) {
      bestScore = score;
      bestPos = i;
    }
  }

  const mergeLookup = buildMergeLookup(sheet);

  // Determine if headers span 1 row, 2 rows (Subject + GR/GP), or 3 rows (Code + Subject Name + GR/GP)
  const headerPosList: number[] = [bestPos];
  let subHeaderPos: number | null = null;

  if (bestPos + 1 < nonEmptyMatrixIndices.length) {
    const nextRow = matrix[nonEmptyMatrixIndices[bestPos + 1]] ?? [];
    if (rowHasSubheaderTokens(nextRow, maxCols)) {
      subHeaderPos = bestPos + 1;
      // Check if row right above bestPos contains course codes (e.g. 24CS41, 23CS41) aligned over subject names
      if (bestPos > 0) {
        const prevRow = matrix[nonEmptyMatrixIndices[bestPos - 1]] ?? [];
        if (rowCourseCodeHits(prevRow, maxCols) >= 2 && rowCourseCodeHits(matrix[nonEmptyMatrixIndices[bestPos]] ?? [], maxCols) === 0) {
          headerPosList.unshift(bestPos - 1);
        }
      }
    } else if (bestPos + 2 < nonEmptyMatrixIndices.length) {
      const thirdRow = matrix[nonEmptyMatrixIndices[bestPos + 2]] ?? [];
      if (rowHasSubheaderTokens(thirdRow, maxCols)) {
        headerPosList.push(bestPos + 1);
        subHeaderPos = bestPos + 2;
      }
    }
  }

  const dataStartPos = subHeaderPos !== null ? subHeaderPos + 1 : bestPos + 1;
  if (dataStartPos >= nonEmptyMatrixIndices.length) {
    return [];
  }

  const parentRows = headerPosList.map((pos) => {
    const origIdx = nonEmptyMatrixIndices[pos];
    return fillMergedRow(matrix[origIdx] ?? [], origIdx, maxCols, mergeLookup);
  });
  const subHeaderRow = subHeaderPos !== null
    ? fillMergedRow(matrix[nonEmptyMatrixIndices[subHeaderPos]] ?? [], nonEmptyMatrixIndices[subHeaderPos], maxCols, mergeLookup)
    : [];

  // Forward-fill parent header layers across unlabeled sibling columns when a subheader specifies GR / GP / Credits
  const lastParents = parentRows.map(() => '');
  const finalHeaders: string[] = [];
  const usedNames = new Set<string>();

  for (let c = 0; c < maxCols; c++) {
    const subRaw = subHeaderPos !== null ? (subHeaderRow[c] ?? '') : '';
    const subNorm = subRaw ? normalizeSubheaderToken(subRaw) ?? subRaw : '';

    const layerParts: string[] = [];
    for (let layer = 0; layer < parentRows.length; layer++) {
      let cellTxt = parentRows[layer][c] ?? '';
      if (cellTxt) {
        lastParents[layer] = cellTxt;
      } else if (subHeaderPos !== null && subNorm && lastParents[layer]) {
        cellTxt = lastParents[layer];
      }
      if (cellTxt && !layerParts.some((p) => p.toLowerCase() === cellTxt.toLowerCase())) {
        layerParts.push(cellTxt);
      }
    }

    // Put course code part first if a separate layer has the code while an earlier layer has only title
    layerParts.sort((a, b) => {
      const aCode = /\b(?:\d{2}|[a-z]\d{2})?[a-z]{1,6}\s*-?\s*\d{2,4}[a-z0-9]*\b/i.test(a) ? 0 : 1;
      const bCode = /\b(?:\d{2}|[a-z]\d{2})?[a-z]{1,6}\s*-?\s*\d{2,4}[a-z0-9]*\b/i.test(b) ? 0 : 1;
      return aCode - bCode;
    });

    const top = layerParts.join(' ').trim();
    let combined = '';
    if (top && subNorm) {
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

    if (!hasValue) continue;

    // Skip repeated page headers / LTPS credit lines when an Excel workbook was exported from a multi-page PDF
    const cellStrings = Object.values(obj)
      .map((v) => (v === null || v === undefined ? '' : String(v).trim()))
      .filter(Boolean);
    const isRepeatedHeaderRow =
      cellStrings.some((s) => /^usn$/i.test(s) || /^sl\.?\s*no\.?$/i.test(s)) ||
      cellStrings.filter((s) => /^(gr|gp)$/i.test(s)).length >= 2 ||
      cellStrings.filter((s) => /^\d+:\d+:\d+:\d+$/.test(s)).length >= 2;

    if (!isRepeatedHeaderRow) {
      cleanRows.push(obj);
    }
  }

  return cleanRows;
}
