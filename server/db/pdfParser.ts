import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';

interface PdfTextItem {
  str: string;
  x: number;
  y: number;
  width: number;
}

interface PdfLine {
  y: number;
  items: PdfTextItem[];
}

interface BandColumn {
  key: string;
  label: string;
  centerX: number;
  minX: number;
  maxX: number;
}

const USABLE_GRADE_HEADER_STOP = /^(sl\s*no\.?|usn|name|gr|gp|semester|course|branch\/dept|academic|no\s+of\s+pages|provisional|m\.s\.|autonomous|examination)$/i;

function normalizeSpaces(s: string): string {
  return s.replace(/\s+/g, ' ').trim();
}

function groupItemsIntoLines(items: PdfTextItem[], yTolerance = 3.5): PdfLine[] {
  const sorted = [...items].sort((a, b) => b.y - a.y || a.x - b.x);
  const lines: PdfLine[] = [];

  for (const item of sorted) {
    if (!item.str || !item.str.trim()) continue;
    const last = lines[lines.length - 1];
    if (last && Math.abs(last.y - item.y) <= yTolerance) {
      last.items.push(item);
      last.y = (last.y * (last.items.length - 1) + item.y) / last.items.length;
    } else {
      lines.push({ y: item.y, items: [item] });
    }
  }

  for (const line of lines) {
    line.items.sort((a, b) => a.x - b.x);
  }
  return lines;
}

function mergeAdjacentTokensOnLine(items: PdfTextItem[], gapThreshold = 6): PdfTextItem[] {
  if (items.length === 0) return [];
  const sorted = [...items].sort((a, b) => a.x - b.x);
  const merged: PdfTextItem[] = [{ ...sorted[0] }];
  for (let i = 1; i < sorted.length; i++) {
    const prev = merged[merged.length - 1];
    const curr = sorted[i];
    const prevEnd = prev.x + (prev.width || prev.str.length * 4.5);
    if (curr.x - prevEnd <= gapThreshold) {
      prev.str = `${prev.str} ${curr.str}`.replace(/\s+/g, ' ').trim();
      prev.width = Math.max(prev.width, curr.x + curr.width - prev.x);
    } else {
      merged.push({ ...curr });
    }
  }
  return merged;
}

function parseLtpsCredits(ltps: string): number | null {
  const m = ltps.trim().match(/^(\d+):(\d+):(\d+):(\d+)$/);
  if (!m) return null;
  return Number(m[1]) + Number(m[2]) + Number(m[3]) + Number(m[4]);
}

function normalizeSummaryHeader(raw: string): string {
  const upper = normalizeSpaces(raw).toUpperCase();
  if (/CRDT.*ACQ|CREDITS?.*ACQ|CREDITS?.*EARN|EARNED\s*CREDITS?/.test(upper)) return 'Credits Acquired';
  if (/CRDT.*REGD|CREDITS?.*REG/.test(upper)) return 'Credits Registered';
  if (upper === 'SGPA') return 'SGPA';
  if (upper === 'CGPA') return 'CGPA';
  if (/TGP\s*PRV/.test(upper)) return 'TGP Prev';
  if (/TCRE\s*PREV/.test(upper)) return 'TCRE Prev';
  if (/CUML\s*PNTS/.test(upper)) return 'Cumulative Points';
  if (/CUML\s*CRDTS/.test(upper)) return 'Cumulative Credits';
  if (/CUML\s*REG/.test(upper)) return 'Cumulative Reg Credits';
  if (/ACK\s*NO/.test(upper)) return 'ACK No';
  return normalizeSpaces(raw);
}

function isUsnLike(val: string): boolean {
  return /^\d[A-Z]{2}\d{2}[A-Z]{2,4}\d{2,4}(?:-T)?$/i.test(val.trim());
}

function normalizeUsnAndName(
  rawUsn: string,
  rawName: string
): { usn: string; name: string } {
  let usn = normalizeSpaces(rawUsn);
  let name = normalizeSpaces(rawName);

  // Handle PDF extraction where USN (or lateral "-T") touches/merges with name:
  // e.g. "1MS21CS401-TSATYA NARAYANA" or "1MS21CS412-T SIMON PHILIPS P"
  const fusedUsn = usn.match(/^(\d[A-Z]{2}\d{2}[A-Z]{2,4}\d{2,4}(?:-T)?)\s*([A-Z].*)$/i);
  if (fusedUsn) {
    usn = fusedUsn[1].toUpperCase();
    const extraName = fusedUsn[2].trim();
    if (!name) {
      name = extraName;
    } else if (!name.toUpperCase().includes(extraName.toUpperCase())) {
      name = `${extraName} ${name}`.trim();
    }
  } else {
    usn = usn.toUpperCase();
  }

  // Also handle "-T " sitting at the start of Name column
  if (isUsnLike(usn) && !usn.endsWith('-T') && /^-\s*T\b/i.test(name)) {
    usn = `${usn}-T`;
    name = name.replace(/^-\s*T\s*/i, '').trim();
  }

  return { usn, name };
}

function assignColumnByX(x: number, columns: BandColumn[]): BandColumn | null {
  for (const col of columns) {
    if (x >= col.minX && x < col.maxX) return col;
  }
  let best: BandColumn | null = null;
  let bestDist = Infinity;
  for (const col of columns) {
    const d = Math.abs(x - col.centerX);
    if (d < bestDist && d <= 42) {
      bestDist = d;
      best = col;
    }
  }
  return best;
}

function buildMsritPageColumns(items: PdfTextItem[]): {
  headerBottomY: number;
  columns: BandColumn[];
  slCol: BandColumn;
  usnCol: BandColumn;
  nameCol: BandColumn;
} | null {
  const slItem = items.find((i) => /^sl\.?\s*no\.?$/i.test(normalizeSpaces(i.str)));
  const usnItem = items.find((i) => /^usn$/i.test(normalizeSpaces(i.str)));
  const nameItem = items.find((i) => /^name$/i.test(normalizeSpaces(i.str)));

  if (!slItem || !usnItem || !nameItem) return null;

  const grItems = items
    .filter((i) => /^gr$/i.test(normalizeSpaces(i.str)))
    .sort((a, b) => a.x - b.x);
  const gpItems = items
    .filter((i) => /^gp$/i.test(normalizeSpaces(i.str)))
    .sort((a, b) => a.x - b.x);

  const defaultRightStart = nameItem.x + 85;
  const rightStartX =
    grItems.length > 0
      ? Math.max(nameItem.x + 35, Math.min(defaultRightStart, grItems[0].x - 24))
      : defaultRightStart;

  const slCol: BandColumn = {
    key: 'Sl No',
    label: 'Sl No',
    centerX: slItem.x + 8,
    minX: 0,
    maxX: (slItem.x + usnItem.x) / 2 - 4,
  };
  const usnCol: BandColumn = {
    key: 'USN',
    label: 'USN',
    centerX: usnItem.x + 10,
    minX: slCol.maxX,
    maxX: usnItem.x + (nameItem.x - usnItem.x) * 0.42,
  };
  const nameCol: BandColumn = {
    key: 'Name',
    label: 'Name',
    centerX: nameItem.x + 15,
    minX: usnCol.maxX,
    maxX: rightStartX,
  };

  if (grItems.length > 0) {
    // Subject Grades + GP page — detect banner lines above the table header dynamically
    const grY = grItems[0].y;
    const bannerYs = items
      .filter(
        (it) =>
          it.y > grY + 35 &&
          /^(semester\s*:|course\s*:|branch\/dept\s*:|academic\s*year|provisional\s+grade\s+report)/i.test(
            normalizeSpaces(it.str)
          )
      )
      .map((it) => it.y);
    const minBannerY = bannerYs.length > 0 ? Math.min(...bannerYs) : Infinity;
    const headerTopY = Math.min(minBannerY - 4, Math.max(slItem.y, grY) + 95);
    const subjectBlocks: Array<{
      code: string;
      name: string;
      credits: number | null;
      grX: number;
      gpX: number | null;
      gradeKey: string;
      gpKey?: string;
    }> = [];

    for (let i = 0; i < grItems.length; i++) {
      const gr = grItems[i];
      const nextGrX = i + 1 < grItems.length ? grItems[i + 1].x : Infinity;
      const matchingGp = gpItems.find((g) => g.x > gr.x && g.x < nextGrX - 10);
      const colCenterX = matchingGp ? (gr.x + matchingGp.x) / 2 : gr.x + 10;
      const spanHalf = i + 1 < grItems.length ? (grItems[i + 1].x - gr.x) / 2 : 46;
      const spanMinX = Math.max(rightStartX - 15, gr.x - 26);
      const spanMaxX = Math.min(nextGrX - 18, colCenterX + spanHalf);

      const headerItems = items
        .filter(
          (it) =>
            it.y > grY + 3 &&
            it.y <= headerTopY &&
            it.x >= spanMinX &&
            it.x <= spanMaxX &&
            !USABLE_GRADE_HEADER_STOP.test(normalizeSpaces(it.str))
        )
        .sort((a, b) => b.y - a.y || a.x - b.x);

      const ltpsItem = headerItems.find((it) => /^\d+:\d+:\d+:\d+$/.test(normalizeSpaces(it.str)));
      let credits = ltpsItem ? parseLtpsCredits(ltpsItem.str) : null;

      const textLines = groupItemsIntoLines(
        headerItems.filter((it) => it !== ltpsItem),
        3.5
      )
        .map((l) => mergeAdjacentTokensOnLine(l.items, 18).map((x) => x.str).join(' '))
        .map(normalizeSpaces)
        .filter(Boolean);

      const inlineLtpsLine = textLines.find((ln) => /\b\d+:\d+:\d+:\d+\b/.test(ln));
      if (credits === null && inlineLtpsLine) {
        const m = inlineLtpsLine.match(/\b(\d+:\d+:\d+:\d+)\b/);
        if (m) credits = parseLtpsCredits(m[1]);
      }

      const cleanedLines = textLines
        .map((ln) => ln.replace(/\b\d+:\d+:\d+:\d+\b/g, '').trim())
        .filter(Boolean);

      // 1. Exact course code line (e.g. "24CS41", "24CS 41", "CS33(O)")
      const pureCodeIdx = cleanedLines.findIndex((ln) =>
        /^(?:\d{2}[A-Z]{1,6}|[A-Z]{2,8})\s*-?\s*\d{2,4}[A-Z0-9()]*$/i.test(ln)
      );

      let code = '';
      let cleanTitle = '';
      if (pureCodeIdx >= 0) {
        code = cleanedLines[pureCodeIdx].replace(/[\s-]+/g, '').toUpperCase();
        cleanTitle = cleanedLines.filter((_, idx) => idx !== pureCodeIdx).join(' ');
      } else {
        // 2. Fallback: find course code token embedded inside a line (e.g. "24CS41 Data Structures")
        const tokenRegex = /\b((?:\d{2}|[A-Z]\d{2})?[A-Z]{1,6}\s*-?\s*\d{2,4}[A-Z0-9]*(?:\([A-Z0-9]+\))?)\b/i;
        const lineWithCodeIdx = cleanedLines.findIndex((ln) => tokenRegex.test(ln));
        if (lineWithCodeIdx >= 0) {
          const match = cleanedLines[lineWithCodeIdx].match(tokenRegex)!;
          code = match[1].replace(/[\s-]+/g, '').toUpperCase();
          cleanTitle = cleanedLines
            .map((ln, idx) => (idx === lineWithCodeIdx ? ln.replace(match[0], '').trim() : ln))
            .filter(Boolean)
            .join(' ');
        } else {
          code = (cleanedLines[0] ?? `SUB_${i + 1}`).replace(/\s+/g, '');
          cleanTitle = cleanedLines.slice(1).join(' ');
        }
      }

      cleanTitle = cleanTitle
        .replace(/Mathematics-\s*II\s+I\b/gi, 'Mathematics-III')
        .replace(/Mathematics-\s*I\s+I\b/gi, 'Mathematics-II')
        .replace(/\s+/g, ' ')
        .trim();

      const creditSuffix = credits !== null ? ` [${credits} Cr]` : '';
      const displayLabel = cleanTitle ? `${code} ${cleanTitle}` : code;
      const gradeKey = `${displayLabel}${creditSuffix} Grade`;
      const gpKey = matchingGp ? `${displayLabel} GP` : undefined;

      subjectBlocks.push({
        code,
        name: cleanTitle || code,
        credits,
        grX: gr.x,
        gpX: matchingGp ? matchingGp.x : null,
        gradeKey,
        gpKey,
      });
    }

    // Build exact X column intervals for all GR and GP slots
    const rawSlots: Array<{ key: string; label: string; centerX: number }> = [];
    for (const blk of subjectBlocks) {
      rawSlots.push({ key: blk.gradeKey, label: blk.gradeKey, centerX: blk.grX + 4 });
      if (blk.gpKey && blk.gpX !== null) {
        rawSlots.push({ key: blk.gpKey, label: blk.gpKey, centerX: blk.gpX + 6 });
      }
    }
    rawSlots.sort((a, b) => a.centerX - b.centerX);

    const dynamicCols: BandColumn[] = rawSlots.map((slot, idx) => {
      const prevCenter = idx > 0 ? rawSlots[idx - 1].centerX : rightStartX;
      const nextCenter = idx + 1 < rawSlots.length ? rawSlots[idx + 1].centerX : slot.centerX + 45;
      return {
        key: slot.key,
        label: slot.label,
        centerX: slot.centerX,
        minX: idx === 0 ? rightStartX : (prevCenter + slot.centerX) / 2,
        maxX: idx + 1 < rawSlots.length ? (slot.centerX + nextCenter) / 2 : Infinity,
      };
    });

    if (dynamicCols.length > 0) {
      nameCol.maxX = dynamicCols[0].minX;
    }

    return {
      headerBottomY: grY - 3,
      columns: [slCol, usnCol, nameCol, ...dynamicCols],
      slCol,
      usnCol,
      nameCol,
    };
  }

  // Summary metrics page (CRDT ACQ IN CRNT SEM, CRDT REGD IN CRNT SEM, SGPA, CGPA, etc.)
  const headerBandMinY = Math.min(slItem.y, usnItem.y, nameItem.y) - 14;
  const headerBandMaxY = Math.max(slItem.y, usnItem.y, nameItem.y) + 18;
  const headerMetricItems = items.filter(
    (it) =>
      it.x >= rightStartX - 15 &&
      it.y >= headerBandMinY &&
      it.y <= headerBandMaxY &&
      !/^semester|academic\s*year|branch\/dept|course\s*:|provisional/i.test(normalizeSpaces(it.str))
  );

  // Cluster summary header items horizontally by X proximity
  const sortedX = [...headerMetricItems].sort((a, b) => a.x - b.x);
  const xClusters: Array<{ minX: number; maxX: number; centerX: number; items: PdfTextItem[] }> = [];
  for (const it of sortedX) {
    const itCenter = it.x + (it.width || it.str.length * 4) / 2;
    const last = xClusters[xClusters.length - 1];
    if (last && Math.abs(last.centerX - itCenter) <= 32) {
      last.items.push(it);
      last.minX = Math.min(last.minX, it.x);
      last.maxX = Math.max(last.maxX, it.x + (it.width || it.str.length * 4));
      last.centerX =
        last.items.reduce((s, p) => s + p.x + (p.width || p.str.length * 4) / 2, 0) /
        last.items.length;
    } else {
      xClusters.push({
        minX: it.x,
        maxX: it.x + (it.width || it.str.length * 4),
        centerX: itCenter,
        items: [it],
      });
    }
  }

  const metricCols: BandColumn[] = [];
  const usedMetricNames = new Set<string>();
  xClusters.forEach((cluster, idx) => {
    const lines = groupItemsIntoLines(cluster.items, 3.5);
    const rawHeader = lines.map((l) => l.items.map((x) => x.str).join(' ')).join(' ');
    let label = normalizeSummaryHeader(rawHeader);
    if (!label) label = `Metric_${idx + 1}`;
    while (usedMetricNames.has(label)) {
      label = `${label}_${idx + 1}`;
    }
    usedMetricNames.add(label);

    const prevCenter = idx > 0 ? xClusters[idx - 1].centerX : rightStartX;
    const nextCenter = idx + 1 < xClusters.length ? xClusters[idx + 1].centerX : Infinity;
    metricCols.push({
      key: label,
      label,
      centerX: cluster.centerX,
      minX: idx === 0 ? rightStartX : (prevCenter + cluster.centerX) / 2,
      maxX: Number.isFinite(nextCenter) ? (cluster.centerX + nextCenter) / 2 : Infinity,
    });
  });

  if (metricCols.length === 0) return null;
  nameCol.maxX = metricCols[0].minX;

  return {
    headerBottomY: headerBandMinY,
    columns: [slCol, usnCol, nameCol, ...metricCols],
    slCol,
    usnCol,
    nameCol,
  };
}

function tryExtractMsritMultiBandPdf(pagesItems: PdfTextItem[][]): Array<Record<string, unknown>> | null {
  const orderedKeys: string[] = [];
  const studentMap = new Map<string, Record<string, unknown>>();
  let matchedPages = 0;

  for (const pageItems of pagesItems) {
    const schema = buildMsritPageColumns(pageItems);
    if (!schema) continue;
    matchedPages++;

    const dataItems = pageItems.filter((it) => it.y < schema.headerBottomY);
    const lines = groupItemsIntoLines(dataItems, 4.0);

    for (const line of lines) {
      const slParts: string[] = [];
      const usnParts: string[] = [];
      const nameParts: string[] = [];
      const cellMap = new Map<string, string[]>();

      for (const item of line.items) {
        const text = normalizeSpaces(item.str);
        if (!text) continue;
        // Skip page footer noise
        if (/^no\s+of\s+pages|^\d+\s+of\s+\d+$|^note:/i.test(text)) continue;

        const col = assignColumnByX(item.x + 2, schema.columns);
        if (!col) continue;
        if (col === schema.slCol) {
          slParts.push(text);
        } else if (col === schema.usnCol) {
          usnParts.push(text);
        } else if (col === schema.nameCol) {
          nameParts.push(text);
        } else {
          const arr = cellMap.get(col.key) ?? [];
          arr.push(text);
          cellMap.set(col.key, arr);
        }
      }

      const rawSl = slParts.join(' ').trim();
      const rawUsn = usnParts.join(' ').trim();
      const rawName = nameParts.join(' ').trim();
      const { usn, name } = normalizeUsnAndName(rawUsn, rawName);

      if (!usn || (!isUsnLike(usn) && !/^\d+$/.test(rawSl))) {
        continue;
      }

      let record = studentMap.get(usn);
      if (!record) {
        record = {
          'Sl No': /^\d+$/.test(rawSl) ? Number(rawSl) : studentMap.size + 1,
          USN: usn,
          Name: name,
        };
        studentMap.set(usn, record);
      } else if (name && (!record.Name || String(record.Name).length < name.length)) {
        record.Name = name;
      }

      for (const col of schema.columns) {
        if (col === schema.slCol || col === schema.usnCol || col === schema.nameCol) continue;
        if (!orderedKeys.includes(col.key)) {
          orderedKeys.push(col.key);
        }
        const vals = cellMap.get(col.key);
        if (vals && vals.length > 0) {
          const combined = normalizeSpaces(vals.join(' '));
          if (combined) {
            record[col.key] = combined;
          }
        }
      }
    }
  }

  if (matchedPages === 0 || studentMap.size === 0) {
    return null;
  }

  // Ensure every student object carries all keys cleanly (null where empty/absent)
  const finalHeaders = ['Sl No', 'USN', 'Name', ...orderedKeys];
  return Array.from(studentMap.values()).map((rec) => {
    const normalized: Record<string, unknown> = {};
    for (const h of finalHeaders) {
      normalized[h] = rec[h] !== undefined ? rec[h] : null;
    }
    return normalized;
  });
}

function extractGenericTableFromPdf(pagesItems: PdfTextItem[][]): Array<Record<string, unknown>> {
  const allLines: PdfLine[] = [];
  for (const pageItems of pagesItems) {
    allLines.push(...groupItemsIntoLines(pageItems, 3.5));
  }

  // Locate best header row with >= 3 distinct columns
  let headerIdx = -1;
  let headerTokens: PdfTextItem[] = [];
  for (let i = 0; i < Math.min(allLines.length, 30); i++) {
    const merged = mergeAdjacentTokensOnLine(allLines[i].items, 10);
    if (merged.length >= 3) {
      headerIdx = i;
      headerTokens = merged;
      break;
    }
  }

  if (headerIdx === -1 || headerTokens.length < 2) {
    throw new Error('Could not detect a structured table in this PDF file.');
  }

  const headers: string[] = [];
  const used = new Set<string>();
  const colBounds: Array<{ name: string; centerX: number; minX: number; maxX: number }> = [];

  headerTokens.forEach((tok, idx) => {
    let label = normalizeSpaces(tok.str) || `Column_${idx + 1}`;
    while (used.has(label)) {
      label = `${label}_${idx + 1}`;
    }
    used.add(label);
    headers.push(label);

    const center = tok.x + (tok.width || tok.str.length * 4) / 2;
    const prevCenter =
      idx > 0
        ? headerTokens[idx - 1].x + (headerTokens[idx - 1].width || headerTokens[idx - 1].str.length * 4) / 2
        : 0;
    const nextCenter =
      idx + 1 < headerTokens.length
        ? headerTokens[idx + 1].x + (headerTokens[idx + 1].width || headerTokens[idx + 1].str.length * 4) / 2
        : Infinity;

    colBounds.push({
      name: label,
      centerX: center,
      minX: idx === 0 ? 0 : (prevCenter + center) / 2,
      maxX: Number.isFinite(nextCenter) ? (center + nextCenter) / 2 : Infinity,
    });
  });

  const rows: Array<Record<string, unknown>> = [];
  const headerSig = headers.join('|').toLowerCase();

  for (let i = headerIdx + 1; i < allLines.length; i++) {
    const merged = mergeAdjacentTokensOnLine(allLines[i].items, 6);
    if (merged.length === 0) continue;

    // Skip repeated page headers
    const lineSig = merged.map((m) => normalizeSpaces(m.str)).join('|').toLowerCase();
    if (lineSig === headerSig) continue;

    const record: Record<string, unknown> = {};
    for (const h of headers) record[h] = null;

    let filled = 0;
    for (const item of merged) {
      const text = normalizeSpaces(item.str);
      if (!text) continue;
      const itemCenter = item.x + (item.width || text.length * 3.5) / 2;
      const col =
        colBounds.find((b) => itemCenter >= b.minX && itemCenter < b.maxX) ??
        colBounds[colBounds.length - 1];
      if (!col) continue;
      const prevVal = record[col.name];
      record[col.name] = prevVal ? `${String(prevVal)} ${text}`.trim() : text;
      if (record[col.name]) filled++;
    }

    if (filled >= 2) {
      rows.push(record);
    }
  }

  if (rows.length === 0) {
    throw new Error('No tabular data rows were found inside this PDF.');
  }
  return rows;
}

export async function extractRowsFromPdfBuffer(
  buffer: Buffer
): Promise<Array<Record<string, unknown>>> {
  const data = new Uint8Array(buffer);
  const doc = await pdfjsLib.getDocument({
    data,
    verbosity: 0,
    useWorkerFetch: false,
  }).promise;

  const pagesItems: PdfTextItem[][] = [];
  for (let pageNum = 1; pageNum <= doc.numPages; pageNum++) {
    const page = await doc.getPage(pageNum);
    const textContent = await page.getTextContent();
    const items: PdfTextItem[] = [];
    for (const raw of textContent.items) {
      if (!('str' in raw) || typeof raw.str !== 'string') continue;
      if (!raw.str.trim()) continue;
      const transform = Array.isArray(raw.transform) ? raw.transform : [1, 0, 0, 1, 0, 0];
      items.push({
        str: raw.str,
        x: Number(transform[4] ?? 0),
        y: Number(transform[5] ?? 0),
        width: Number(raw.width ?? 0),
      });
    }
    pagesItems.push(items);
  }

  const msritRows = tryExtractMsritMultiBandPdf(pagesItems);
  if (msritRows && msritRows.length > 0) {
    return msritRows;
  }

  return extractGenericTableFromPdf(pagesItems);
}
