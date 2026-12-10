import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';

export class ScannedPdfNoTextError extends Error {
  constructor(
    message = 'PDF ini kelihatan seperti imbasan gambar tanpa teks digital yang boleh dibaca. Tukar enjin kepada "AI Gemini (Imbasan)" untuk memproses fail ini.'
  ) {
    super(message);
    this.name = 'ScannedPdfNoTextError';
  }
}

interface PositionedTextItem {
  str: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PdfVisualCell {
  text: string;
  xStart: number;
  xEnd: number;
  xCenter: number;
}

export interface PdfVisualLine {
  pageNumber: number;
  y: number;
  text: string;
  plainText: string;
  cells: string[];
  positionedCells: PdfVisualCell[];
}

export interface ExtractedPdfCrossCheckMatch {
  matchValue: string;
  alternativeIdentifiers: string[];
  newHakmilikId: string;
  evidence: string;
}

export interface LocalCrossCheckResult {
  documentSummary: string;
  matches: ExtractedPdfCrossCheckMatch[];
  extractedCharCount: number;
  pageCount: number;
  rawTextPreview: string;
  candidateTokens: string[];
}

function normalizeSpace(s: string): string {
  return s.replace(/\s+/g, ' ').trim();
}

function normalizeIdCompact(s: string): string {
  return s.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function canonicalizeTitleToken(val: string): string {
  let upper = val.trim().toUpperCase();
  if (!upper) return '';
  upper = upper
    .replace(/\bGERAN\s+MUKIM\b/g, 'GM')
    .replace(/\bGERAN\s+NEGERI\b/g, 'GRN')
    .replace(/\bPAJAKAN\s+MUKIM\b/g, 'PM')
    .replace(/\bPAJAKAN\s+NEGERI\b/g, 'PN')
    .replace(/\bGERAN\b/g, 'GRN')
    .replace(/H\.?\s*S\.?\s*\(\s*M\s*\)/g, 'HSM')
    .replace(/H\.?\s*S\.?\s*\(\s*D\s*\)/g, 'HSD')
    .replace(/Q\.?\s*T\.?\s*\(\s*M\s*\)/g, 'QTM')
    .replace(/Q\.?\s*T\.?\s*\(\s*R\s*\)/g, 'QTR')
    .replace(/G\.?\s*R\.?\s*N\.?/g, 'GRN')
    .replace(/G\.?\s*M\.?/g, 'GM')
    .replace(/P\.?\s*M\.?/g, 'PM')
    .replace(/P\.?\s*N\.?/g, 'PN')
    .replace(/C\.?\s*T\.?/g, 'CT')
    .replace(/E\.?\s*M\.?\s*R\.?/g, 'EMR')
    .replace(/M\.?\s*C\.?\s*L\.?/g, 'MCL');

  const compact = upper.replace(/[^A-Z0-9]/g, '');
  const upiMatch = compact.match(
    /^(?:\d{6})?(GRN|HSM|HSD|GM|PM|PN|QTM|QTR|CT|EMR|MCL|GTL)0*(\d+[A-Z0-9]*)$/
  );
  if (upiMatch) {
    return `${upiMatch[1]}${upiMatch[2]}`;
  }
  return compact;
}

/**
 * Extracts structured visual lines (sorted top-to-bottom, left-to-right)
 * directly from the PDF text layer with zero external API calls.
 */
export async function extractStructuredPdfLines(pdfBuffer: Buffer): Promise<{
  lines: PdfVisualLine[];
  fullText: string;
  pageCount: number;
  charCount: number;
  alnumCount: number;
  readableRatio: number;
}> {
  const uint8 = new Uint8Array(pdfBuffer);
  const loadingTask = pdfjsLib.getDocument({
    data: uint8,
    useWorkerFetch: false,
    verbosity: 0,
  });

  const pdfDoc = await loadingTask.promise;
  const pageCount = pdfDoc.numPages;
  const allLines: PdfVisualLine[] = [];

  try {
    for (let pageNum = 1; pageNum <= pageCount; pageNum++) {
      const page = await pdfDoc.getPage(pageNum);
      const textContent = await page.getTextContent();
      const rawItems: PositionedTextItem[] = [];

      for (const item of textContent.items) {
        if (!('str' in item)) continue;
        // Strip null bytes / control characters from broken CID fonts
        const text = item.str.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFD]/g, '');
        if (!text || !text.trim()) continue;
        const transform = Array.isArray(item.transform) ? item.transform : [1, 0, 0, 1, 0, 0];
        const height = Math.abs(Number(transform[3] ?? transform[0] ?? 10)) || 10;
        rawItems.push({
          str: text,
          x: Number(transform[4] ?? 0),
          y: Number(transform[5] ?? 0),
          width: Number(item.width ?? 0),
          height,
        });
      }

      // Strictly transitive Y sort (top-to-bottom) first
      rawItems.sort((a, b) => b.y - a.y);

      const rowBuckets: { y: number; tol: number; items: PositionedTextItem[] }[] = [];
      for (const item of rawItems) {
        const lastBucket = rowBuckets[rowBuckets.length - 1];
        const rowTol = lastBucket ? Math.max(4.0, Math.min(7.5, lastBucket.tol)) : 4.5;
        if (lastBucket && Math.abs(lastBucket.y - item.y) <= rowTol) {
          lastBucket.items.push(item);
        } else {
          rowBuckets.push({
            y: item.y,
            tol: Math.max(4.0, item.height * 0.45),
            items: [item],
          });
        }
      }

      for (const bucket of rowBuckets) {
        bucket.items.sort((a, b) => a.x - b.x);

        // Deduplicate fake-bold overlapping spans (identical text printed <= 1.8pt apart)
        const deduped: PositionedTextItem[] = [];
        for (const item of bucket.items) {
          const prev = deduped[deduped.length - 1];
          if (
            prev &&
            Math.abs(item.x - prev.x) <= 1.8 &&
            Math.abs(item.y - prev.y) <= 1.8 &&
            item.str.trim() === prev.str.trim()
          ) {
            continue;
          }
          deduped.push(item);
        }

        const positionedCells: PdfVisualCell[] = [];
        let currentCell = '';
        let currentCellStartX: number | null = null;
        let prevEndX: number | null = null;

        for (const item of deduped) {
          const piece = item.str;
          const approxWidth =
            item.width > 0.5 ? item.width : piece.length * Math.max(3.2, item.height * 0.45);
          const colGapThreshold = Math.max(15, item.height * 1.45);
          const spaceGapThreshold = Math.max(1.8, item.height * 0.18);

          if (prevEndX !== null) {
            const gap = item.x - prevEndX;
            if (gap > colGapThreshold) {
              const trimmedCell = normalizeSpace(currentCell);
              if (trimmedCell && currentCellStartX !== null) {
                positionedCells.push({
                  text: trimmedCell,
                  xStart: currentCellStartX,
                  xEnd: prevEndX,
                  xCenter: (currentCellStartX + prevEndX) / 2,
                });
              }
              currentCell = piece;
              currentCellStartX = item.x;
            } else if (gap > spaceGapThreshold) {
              currentCell += ' ' + piece;
            } else {
              currentCell += piece;
            }
          } else {
            currentCell = piece;
            currentCellStartX = item.x;
          }
          prevEndX = item.x + approxWidth;
        }
        const finalCell = normalizeSpace(currentCell);
        if (finalCell && currentCellStartX !== null && prevEndX !== null) {
          positionedCells.push({
            text: finalCell,
            xStart: currentCellStartX,
            xEnd: prevEndX,
            xCenter: (currentCellStartX + prevEndX) / 2,
          });
        }

        const cells = positionedCells.map((c) => c.text);
        const lineText = normalizeSpace(cells.join(' | '));
        const plainText = normalizeSpace(cells.join(' '));
        if (plainText) {
          allLines.push({
            pageNumber: pageNum,
            y: bucket.y,
            text: lineText,
            plainText,
            cells,
            positionedCells,
          });
        }
      }
    }
  } finally {
    await pdfDoc.cleanup();
    await loadingTask.destroy();
  }

  const fullText = allLines.map((l) => l.plainText).join('\n');
  const compactChars = fullText.replace(/\s+/g, '');
  const charCount = compactChars.length;
  const alnumCount = (compactChars.match(/[A-Za-z0-9]/g) ?? []).length;
  const readableRatio = charCount > 0 ? alnumCount / charCount : 0;

  return {
    lines: allLines,
    fullText,
    pageCount,
    charCount,
    alnumCount,
    readableRatio,
  };
}

function assertReadablePdfText(alnumCount: number, charCount: number, readableRatio: number): void {
  if (charCount < 15 || alnumCount < 10) {
    throw new ScannedPdfNoTextError();
  }
  // Detect garbled CID/custom font encodings where text layer contains mostly symbols/mojibake
  if (charCount >= 30 && readableRatio < 0.35) {
    throw new ScannedPdfNoTextError(
      'Teks PDF ini menggunakan pengekodan fon tersuai/imbasan yang tidak dapat dibaca secara terus. Tukar enjin kepada "AI Gemini (Imbasan)" untuk membaca fail ini.'
    );
  }
}

const TITLE_PREFIX_PATTERN = [
  'HAKMILIK\\s+SEMENTARA\\s+(?:MUKIM|DAERAH)',
  'H\\.?\\s*S\\.?\\s*\\(\\s*[MD]\\s*\\)',
  'Q\\.?\\s*T\\.?\\s*\\(\\s*[MR]\\s*\\)',
  'GERAN\\s+MUKIM',
  'GERAN\\s+NEGERI',
  'PAJAKAN\\s+NEGERI',
  'PAJAKAN\\s+MUKIM',
  'GERAN',
  'G\\.?\\s*R\\.?\\s*N\\.?',
  'H\\.?\\s*S\\.?\\s*M\\.?',
  'H\\.?\\s*S\\.?\\s*D\\.?',
  'G\\.?\\s*M\\.?',
  'P\\.?\\s*M\\.?',
  'P\\.?\\s*N\\.?',
  'Q\\.?\\s*T\\.?\\s*M\\.?',
  'Q\\.?\\s*T\\.?\\s*R\\.?',
  'C\\.?\\s*T\\.?',
  'E\\.?\\s*M\\.?\\s*R\\.?',
  'M\\.?\\s*C\\.?\\s*L\\.?',
  'G\\.?\\s*T\\.?\\s*L\\.?',
  'K\\.?\\s*P\\.?\\s*P\\.?\\s*U\\.?',
].join('|');

const LOT_PREFIX_PATTERN = 'P\\.?\\s*T\\.?\\s*D\\.?|P\\.?\\s*T\\.?\\s*G\\.?|P\\.?\\s*T\\.?|NO\\.?\\s*LOT|LOT';

/**
 * Extracts Malaysian Land Title IDs (GRN, HSM, HS(M), HSD, HS(D), PN, PM, GM, QT(M), CT, EMR, MCL, KPPU, UPI codes)
 * from a text snippet. Optionally includes secondary Lot/PT identifiers.
 */
export function extractHakmilikTokens(
  snippet: string,
  options?: { includeLotPt?: boolean }
): string[] {
  const results: string[] = [];
  const seenCompact = new Set<string>();

  const pushToken = (raw: string) => {
    const cleaned = normalizeSpace(raw).replace(/^[:\-–—.,;|]+|[:\-–—.,;|]+$/g, '');
    if (cleaned.length < 3) return;
    const compact = normalizeIdCompact(cleaned);
    if (compact.length < 3) return;
    if (seenCompact.has(compact)) return;
    seenCompact.add(compact);
    results.push(cleaned);
  };

  // 1. Full UPI / e-Tanah title IDs e.g. 010203GRN00012345, 04-01-05-HSM-0000148, 100501HS(M)0004567/M1/1/1
  const upiRegex = new RegExp(
    `\\b\\d{2}[\\s-]?\\d{2}[\\s-]?\\d{2}[\\s\\/-]*(?:${TITLE_PREFIX_PATTERN})[\\s\\/-]*\\d{1,12}(?:[\\/-](?:M\\d+|B\\d+|\\d+)){0,4}\\b`,
    'gi'
  );
  for (const m of snippet.matchAll(upiRegex)) {
    pushToken(m[0].replace(/\s+/g, ''));
  }

  // 2. Standard Malaysian title IDs e.g. HS(M) 1234, H.S.(M) 148, GRN 12345, Geran Mukim 456, KPPU 148, MCL 99
  const stdRegex = new RegExp(
    `(?:^|[^A-Z0-9])((?:${TITLE_PREFIX_PATTERN})\\s*[-/:.#]?\\s*\\d{1,12}(?:[\\/-](?:M\\d+|B\\d+|\\d{1,6})){0,4})(?=\\b|[^A-Z0-9]|$)`,
    'gi'
  );
  for (const m of snippet.matchAll(stdRegex)) {
    const raw = m[1] ?? '';
    // Guard against time strings like "3.00 PM" where digits precede PM (our match starts at PM, so check char before)
    const idx = m.index ?? 0;
    const prefixContext = snippet.slice(Math.max(0, idx - 10), idx + 1);
    if (/\d[:.]\d{2}\s*$/i.test(prefixContext)) continue;
    pushToken(raw);
  }

  // 3. Optional secondary Lot / PT / PTD / PTG tokens
  if (options?.includeLotPt) {
    const lotRegex = new RegExp(
      `(?:^|[^A-Z0-9])((?:${LOT_PREFIX_PATTERN})\\s*[-/:.#]?\\s*\\d{1,10}(?:[\\/-]\\d{1,6})?)(?=\\b|[^A-Z0-9]|$)`,
      'gi'
    );
    for (const m of snippet.matchAll(lotRegex)) {
      if (m[1]) pushToken(m[1]);
    }
  }

  return results;
}

const OLD_LABEL_RE =
  /(?:id\s*hakmilik\s*(?:lama|asal|terdahulu|sebelumnya)|no\.?\s*hakmilik\s*(?:lama|asal|terdahulu|sebelumnya)|hakmilik\s*\(?(?:lama|asal|terdahulu|sebelumnya|dibatalkan)\)?|bekas\s*hakmilik|sambungan\s*daripada|daripada\s*hakmilik|menggantikan\s*(?:no\.?\s*)?hakmilik|previous\s*title|former\s*title)/i;

const NEW_LABEL_RE =
  /(?:id\s*hakmilik\s*(?:ba(?:ha)?ru|sambungan|terba(?:ha)?ru|pengganti)|no\.?\s*hakmilik\s*(?:ba(?:ha)?ru|sambungan|terba(?:ha)?ru|pengganti)|hakmilik\s*\(?(?:ba(?:ha)?ru|sambungan|terba(?:ha)?ru|pengganti)\)?|digantikan\s*(?:dengan|oleh|kepada)\s*(?:no\.?\s*)?hakmilik|new\s*title)/i;

const HEADER_TITLE_LABEL_RE =
  /(?:jenis\s*(?:dan|&)\s*no\.?\s*hakmilik|id\s*hakmilik|no\.?\s*hakmilik)/i;

const TITLE_TYPE_ONLY_LABEL_RE = /(?:jenis\s*hakmilik(?:\s*(?:lama|asal|terdahulu|ba(?:ha)?ru))?)/i;

const REF_OR_DATE_NOISE_RE = /^(?:\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}|\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})$/;

function extractValueAfterLabel(
  text: string,
  labelPattern: RegExp,
  stopAtPattern?: RegExp
): string | null {
  const m = text.match(labelPattern);
  if (!m) return null;
  let tail = text.slice((m.index ?? 0) + m[0].length).trim();
  if (!tail) return null;

  // Prevent bleeding into a competing label on the same visual line
  if (stopAtPattern) {
    const stopMatch = tail.match(stopAtPattern);
    if (stopMatch && typeof stopMatch.index === 'number') {
      tail = tail.slice(0, stopMatch.index).trim();
    }
  }
  if (!tail) return null;

  const tokens = extractHakmilikTokens(tail, { includeLotPt: false });
  if (tokens.length > 0) return tokens[0];

  const lotTokens = extractHakmilikTokens(tail, { includeLotPt: true });
  if (lotTokens.length > 0) return lotTokens[0];

  // Fallback: capture alphanumeric/numeric code immediately after colon/pipe/separator
  const rawMatch = tail.match(/^[:\-–—|.\s]*([A-Z0-9][A-Z0-9\/\-]{0,28}(?:\s+\d{1,10})?)/i);
  if (rawMatch?.[1]) {
    const candidate = normalizeSpace(rawMatch[1]);
    if (/\d/.test(candidate) && !REF_OR_DATE_NOISE_RE.test(candidate)) {
      return candidate;
    }
  }
  return null;
}

function buildAlternatives(
  primary: string,
  extraPool: string[],
  excludeIds: string[] = []
): string[] {
  const out: string[] = [];
  const seen = new Set<string>();
  const primaryCompact = normalizeIdCompact(primary);
  const excludedCompact = new Set(
    excludeIds.map((id) => normalizeIdCompact(id)).filter(Boolean)
  );

  const addAlt = (v: string) => {
    const trimmed = normalizeSpace(v);
    if (!trimmed) return;
    const c = normalizeIdCompact(trimmed);
    if (!c || c === primaryCompact || excludedCompact.has(c) || seen.has(c)) return;
    seen.add(c);
    out.push(trimmed);
  };

  if (primary) {
    const canonical = canonicalizeTitleToken(primary);
    if (canonical && canonical !== primaryCompact) {
      addAlt(canonical);
    }
    // Add bare trailing number (3–12 digits) for prefix+number codes (e.g. "HSM 148" -> "148")
    const numMatch = primary.match(/(\d{3,12})$/);
    if (numMatch?.[1]) {
      addAlt(numMatch[1]);
    }
  }

  for (const item of extraPool) {
    addAlt(item);
  }

  return out.slice(0, 14);
}

function extractTrailingDigitsFromFileName(fileName: string): string | null {
  const base = fileName.replace(/\.pdf$/i, '').trim();
  const m = base.match(/(\d{2,10})$/);
  return m?.[1] ?? null;
}

function isNonHakmilikColumnName(text: string): boolean {
  const low = text.toLowerCase();
  if (low.includes('hakmilik') || low.includes('title')) return false;
  return /\b(?:lot|pt|luas|keluasan|pelan|cukai|bil|permohonan|perserahan|mukim|bandar|pekan|daerah|negeri|catatan|tarikh|syarat|pemilik|nama)\b/i.test(
    low
  );
}

function isOldTableHeaderCell(cell: string): boolean {
  const trimmed = cell.trim();
  if (isNonHakmilikColumnName(trimmed)) return false;
  return (
    OLD_LABEL_RE.test(trimmed) ||
    /^(?:\(?\s*(?:lama|asal|terdahulu|bekas|sebelum)\s*\)?|lama\s*\/\s*asal)$/i.test(trimmed)
  );
}

function isNewTableHeaderCell(cell: string): boolean {
  const trimmed = cell.trim();
  if (isNonHakmilikColumnName(trimmed)) return false;
  return (
    NEW_LABEL_RE.test(trimmed) ||
    /^(?:\(?\s*(?:baru|baharu|sambungan|pengganti|selepas)\s*\)?|baru\s*\/\s*baharu)$/i.test(
      trimmed
    )
  );
}

function findNearestParentHeader(
  sub: PdfVisualCell,
  parents: PdfVisualCell[]
): PdfVisualCell | null {
  let best: PdfVisualCell | null = null;
  let bestScore = Number.POSITIVE_INFINITY;

  for (const parent of parents) {
    const overlaps = sub.xEnd >= parent.xStart - 20 && sub.xStart <= parent.xEnd + 20;
    const centerDist = Math.abs(parent.xCenter - sub.xCenter);
    if (!overlaps && centerDist > 125) continue;
    const score = overlaps ? centerDist * 0.5 : centerDist;
    if (score < bestScore) {
      bestScore = score;
      best = parent;
    }
  }
  return best;
}

function findNearestCellByX(
  target: PdfVisualCell,
  rowCells: PdfVisualCell[],
  maxDist = 55
): PdfVisualCell | null {
  let best: PdfVisualCell | null = null;
  let bestDist = Number.POSITIVE_INFINITY;

  for (const cell of rowCells) {
    const overlaps = cell.xEnd >= target.xStart - 16 && cell.xStart <= target.xEnd + 16;
    const dist = Math.abs(cell.xCenter - target.xCenter);
    if (!overlaps && dist > maxDist) continue;
    const score = overlaps ? dist * 0.5 : dist;
    if (score < bestDist) {
      bestDist = score;
      best = cell;
    }
  }
  return best;
}

function pairHasStrictHakmilikDataBelow(
  lines: PdfVisualLine[],
  startLineIdx: number,
  colA: PdfVisualCell,
  colB: PdfVisualCell
): boolean {
  const maxCheck = Math.min(lines.length, startLineIdx + 5);
  for (let j = startLineIdx; j < maxCheck; j++) {
    const row = lines[j];
    const cellA = findNearestCellByX(colA, row.positionedCells, 65);
    const cellB = findNearestCellByX(colB, row.positionedCells, 65);
    const tokA = cellA ? extractHakmilikTokens(cellA.text, { includeLotPt: false }) : [];
    const tokB = cellB ? extractHakmilikTokens(cellB.text, { includeLotPt: false }) : [];
    if (tokA.length > 0 && tokB.length > 0) return true;
  }
  return false;
}

export async function extractCrossCheckFromPdfBuffer(
  pdfBuffer: Buffer,
  fileName: string,
  sampleMatchValues: string[] = []
): Promise<LocalCrossCheckResult> {
  const { lines, fullText, pageCount, charCount, alnumCount, readableRatio } =
    await extractStructuredPdfLines(pdfBuffer);

  assertReadablePdfText(alnumCount, charCount, readableRatio);

  const allDocStrictTokens = extractHakmilikTokens(fullText, { includeLotPt: false });
  const allDocWithLotTokens = extractHakmilikTokens(fullText, { includeLotPt: true });
  const rawTextPreview = lines
    .slice(0, 45)
    .map((l) => `m/s ${l.pageNumber}: ${l.plainText}`)
    .join('\n')
    .slice(0, 1400);

  const matches: ExtractedPdfCrossCheckMatch[] = [];

  // Strategy 1: Multi-row table detection using X-coordinate column geometry (1-line or 2-line colspan headers)
  let activeOldCol: PdfVisualCell | null = null;
  let activeNewCol: PdfVisualCell | null = null;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const nextLine = lines[i + 1];

    if (line.positionedCells.length >= 2) {
      // 1a. Check explicit 1-line header (prefer explicit Hakmilik labels first)
      const explicitOld = line.positionedCells.find((c) => OLD_LABEL_RE.test(c.text));
      const explicitNew = line.positionedCells.find((c) => NEW_LABEL_RE.test(c.text));
      if (explicitOld && explicitNew && explicitOld !== explicitNew) {
        activeOldCol = explicitOld;
        activeNewCol = explicitNew;
        continue;
      }

      // 1b. Check 2-line merged/colspan header via X-coordinate alignment (e.g. Line 1: "ID Hakmilik", Line 2: "Baru | Lama")
      if (nextLine && nextLine.positionedCells.length >= 2) {
        const mergedCells: PdfVisualCell[] = nextLine.positionedCells.map((sub) => {
          const parent = findNearestParentHeader(sub, line.positionedCells);
          const combinedText = parent ? normalizeSpace(`${parent.text} ${sub.text}`) : sub.text;
          return {
            text: combinedText,
            xStart: sub.xStart,
            xEnd: sub.xEnd,
            xCenter: sub.xCenter,
          };
        });

        const explicitMergedOld = mergedCells.find((c) => OLD_LABEL_RE.test(c.text));
        const explicitMergedNew = mergedCells.find((c) => NEW_LABEL_RE.test(c.text));
        if (explicitMergedOld && explicitMergedNew && explicitMergedOld !== explicitMergedNew) {
          activeOldCol = explicitMergedOld;
          activeNewCol = explicitMergedNew;
          i++; // skip sub-header row
          continue;
        }

        // Fallback for 2-line headers where parent didn't say "Hakmilik": match bare Lama/Baru pairs that sit above strict Hakmilik tokens
        const oldSubs = mergedCells.filter((c) => isOldTableHeaderCell(c.text));
        const newSubs = mergedCells.filter((c) => isNewTableHeaderCell(c.text));
        if (oldSubs.length > 0 && newSubs.length > 0) {
          let chosenOld: PdfVisualCell | null = null;
          let chosenNew: PdfVisualCell | null = null;
          for (const o of oldSubs) {
            for (const n of newSubs) {
              if (o === n) continue;
              if (pairHasStrictHakmilikDataBelow(lines, i + 2, o, n)) {
                chosenOld = o;
                chosenNew = n;
                break;
              }
            }
            if (chosenOld && chosenNew) break;
          }
          if (chosenOld && chosenNew) {
            activeOldCol = chosenOld;
            activeNewCol = chosenNew;
            i++;
            continue;
          }
        }
      }

      // 1c. Check single-line bare Lama/Baru headers (e.g. "Lama | Baru") verified by Hakmilik data below
      const bareOlds = line.positionedCells.filter((c) => isOldTableHeaderCell(c.text));
      const bareNews = line.positionedCells.filter((c) => isNewTableHeaderCell(c.text));
      if (bareOlds.length > 0 && bareNews.length > 0) {
        let chosenOld: PdfVisualCell | null = null;
        let chosenNew: PdfVisualCell | null = null;
        for (const o of bareOlds) {
          for (const n of bareNews) {
            if (o === n) continue;
            if (pairHasStrictHakmilikDataBelow(lines, i + 1, o, n)) {
              chosenOld = o;
              chosenNew = n;
              break;
            }
          }
          if (chosenOld && chosenNew) break;
        }
        if (chosenOld && chosenNew) {
          activeOldCol = chosenOld;
          activeNewCol = chosenNew;
          continue;
        }
      }
    }

    if (activeOldCol && activeNewCol) {
      if (/\b(?:disediakan oleh|disahkan oleh|tandatangan|dicetak pada)\b/i.test(line.plainText)) {
        activeOldCol = null;
        activeNewCol = null;
        continue;
      }

      // 1. Prefer strict Hakmilik tokens on the data row matched by horizontal X-center proximity
      const strictCellHits = line.positionedCells
        .map((cell) => ({
          cell,
          tokens: extractHakmilikTokens(cell.text, { includeLotPt: false }),
        }))
        .filter((entry) => entry.tokens.length > 0);

      let oldVal = '';
      let newVal = '';
      let oldCellTokens: string[] = [];

      if (strictCellHits.length >= 2) {
        let bestOldHit = strictCellHits[0];
        let bestOldDist = Math.abs(bestOldHit.cell.xCenter - activeOldCol.xCenter);
        for (const hit of strictCellHits) {
          const d = Math.abs(hit.cell.xCenter - activeOldCol.xCenter);
          if (d < bestOldDist) {
            bestOldDist = d;
            bestOldHit = hit;
          }
        }

        const remainingHits = strictCellHits.filter((h) => h !== bestOldHit);
        let bestNewHit = remainingHits[0];
        let bestNewDist = Math.abs(bestNewHit.cell.xCenter - activeNewCol.xCenter);
        for (const hit of remainingHits) {
          const d = Math.abs(hit.cell.xCenter - activeNewCol.xCenter);
          if (d < bestNewDist) {
            bestNewDist = d;
            bestNewHit = hit;
          }
        }

        oldVal = bestOldHit.tokens[0];
        oldCellTokens = bestOldHit.tokens;
        newVal = bestNewHit.tokens[0];
      } else {
        const rowStrictTokens = extractHakmilikTokens(line.plainText, { includeLotPt: false });
        if (rowStrictTokens.length === 2) {
          if (activeOldCol.xCenter < activeNewCol.xCenter) {
            oldVal = rowStrictTokens[0];
            newVal = rowStrictTokens[1];
          } else {
            oldVal = rowStrictTokens[1];
            newVal = rowStrictTokens[0];
          }
          oldCellTokens = [oldVal];
        } else {
          const oldCell = findNearestCellByX(activeOldCol, line.positionedCells, 55);
          const newCell = findNearestCellByX(activeNewCol, line.positionedCells, 55);
          const oldText = oldCell?.text ?? '';
          const newText = newCell?.text ?? '';
          oldCellTokens = extractHakmilikTokens(oldText, { includeLotPt: true });
          const newTokens = extractHakmilikTokens(newText, { includeLotPt: true });

          oldVal =
            oldCellTokens[0] ??
            (/\d/.test(oldText) && !REF_OR_DATE_NOISE_RE.test(oldText) ? oldText : '');
          newVal =
            newTokens[0] ??
            (/\d/.test(newText) && !REF_OR_DATE_NOISE_RE.test(newText) ? newText : '');
        }
      }

      if (oldVal && newVal && normalizeIdCompact(oldVal) !== normalizeIdCompact(newVal)) {
        matches.push({
          matchValue: oldVal,
          alternativeIdentifiers: buildAlternatives(oldVal, oldCellTokens, [newVal]),
          newHakmilikId: newVal,
          evidence: `Jadual m/s ${line.pageNumber}: ${line.plainText.slice(0, 180)}`,
        });
      }
    }
  }

  if (matches.length > 0) {
    return {
      documentSummary: `Bacaan teks PDF menemui ${matches.length} rekod jadual hakmilik daripada ${fileName} (0 kuota AI).`,
      matches,
      extractedCharCount: charCount,
      pageCount,
      rawTextPreview,
      candidateTokens: allDocWithLotTokens.slice(0, 20),
    };
  }

  // Strategy 2: Labeled Key-Value / Geran / Surat KPPU scanning
  const foundOldCandidates: Array<{ value: string; evidence: string }> = [];
  const foundNewCandidates: Array<{ value: string; evidence: string }> = [];
  const foundHeaderCandidates: Array<{ value: string; evidence: string }> = [];

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const nextLine = lines[i + 1];
    const nextLine2 = lines[i + 2];
    const plain = line.plainText;
    const joinedTwoLines = nextLine ? `${plain} | ${nextLine.plainText}` : plain;

    const hasOldLabel = OLD_LABEL_RE.test(plain);
    const hasNewLabel = NEW_LABEL_RE.test(plain);

    // Handle split "Jenis Hakmilik : HSM" + next line "No. Hakmilik : 148"
    if (TITLE_TYPE_ONLY_LABEL_RE.test(plain) && nextLine && HEADER_TITLE_LABEL_RE.test(nextLine.plainText)) {
      const typeTail = plain.replace(TITLE_TYPE_ONLY_LABEL_RE, '').replace(/^[:\-–—|\s]+/, '').trim();
      const numVal = extractValueAfterLabel(nextLine.plainText, HEADER_TITLE_LABEL_RE);
      if (typeTail && numVal && !/[A-Z]{2,}/i.test(numVal)) {
        const combined = normalizeSpace(`${typeTail} ${numVal}`);
        const combinedTok = extractHakmilikTokens(combined)[0] ?? combined;
        if (hasOldLabel || OLD_LABEL_RE.test(nextLine.plainText)) {
          foundOldCandidates.push({
            value: combinedTok,
            evidence: `m/s ${line.pageNumber}: ${joinedTwoLines.slice(0, 180)}`,
          });
        } else if (hasNewLabel || NEW_LABEL_RE.test(nextLine.plainText)) {
          foundNewCandidates.push({
            value: combinedTok,
            evidence: `m/s ${line.pageNumber}: ${joinedTwoLines.slice(0, 180)}`,
          });
        } else {
          foundHeaderCandidates.push({
            value: combinedTok,
            evidence: `m/s ${line.pageNumber}: ${joinedTwoLines.slice(0, 180)}`,
          });
        }
      }
    }

    if (hasOldLabel) {
      let val = extractValueAfterLabel(plain, OLD_LABEL_RE, NEW_LABEL_RE);
      // Only inspect nextLine if this line is NOT a joint two-column header containing both Old and New labels
      if (!val && !hasNewLabel) {
        val =
          (nextLine ? extractHakmilikTokens(nextLine.plainText, { includeLotPt: false })[0] ?? null : null) ||
          (nextLine2 ? extractHakmilikTokens(nextLine2.plainText, { includeLotPt: false })[0] ?? null : null);
      }
      if (val) {
        foundOldCandidates.push({
          value: val,
          evidence: `m/s ${line.pageNumber}: ${joinedTwoLines.slice(0, 180)}`,
        });
      }
    }

    if (hasNewLabel) {
      let val = extractValueAfterLabel(plain, NEW_LABEL_RE, OLD_LABEL_RE);
      if (!val && !hasOldLabel) {
        val =
          (nextLine ? extractHakmilikTokens(nextLine.plainText, { includeLotPt: false })[0] ?? null : null) ||
          (nextLine2 ? extractHakmilikTokens(nextLine2.plainText, { includeLotPt: false })[0] ?? null : null);
      }
      if (val) {
        foundNewCandidates.push({
          value: val,
          evidence: `m/s ${line.pageNumber}: ${joinedTwoLines.slice(0, 180)}`,
        });
      }
    } else if (HEADER_TITLE_LABEL_RE.test(plain) && !hasOldLabel) {
      let val = extractValueAfterLabel(plain, HEADER_TITLE_LABEL_RE);
      if (!val && nextLine) {
        val = extractHakmilikTokens(nextLine.plainText, { includeLotPt: false })[0] ?? null;
      }
      if (val) {
        // Check if preceding line had a standalone Malay title type heading like "GERAN" or "H.S.(M)"
        const prevLine = i > 0 ? lines[i - 1] : null;
        if (prevLine && /^\d+$/.test(val)) {
          const prevType = prevLine.plainText.match(
            new RegExp(`^(${TITLE_PREFIX_PATTERN})$`, 'i')
          );
          if (prevType?.[1]) {
            val = normalizeSpace(`${prevType[1]} ${val}`);
          }
        }
        foundHeaderCandidates.push({
          value: val,
          evidence: `m/s ${line.pageNumber}: ${joinedTwoLines.slice(0, 180)}`,
        });
      }
    }
  }

  const primaryOld = foundOldCandidates[0]?.value ?? '';
  let primaryNew = foundNewCandidates[0]?.value ?? '';
  if (!primaryNew && foundHeaderCandidates.length > 0) {
    const differentHeader = foundHeaderCandidates.find(
      (c) => normalizeIdCompact(c.value) !== normalizeIdCompact(primaryOld)
    );
    if (differentHeader) {
      primaryNew = differentHeader.value;
    }
  }

  if (primaryOld || primaryNew) {
    if (primaryOld && !primaryNew) {
      const otherToken = allDocStrictTokens.find(
        (t) => normalizeIdCompact(t) !== normalizeIdCompact(primaryOld)
      );
      if (otherToken) {
        primaryNew = otherToken;
      }
    }
    let resolvedOld = primaryOld;
    if (!resolvedOld && primaryNew) {
      const otherStrict = allDocStrictTokens.filter(
        (t) => normalizeIdCompact(t) !== normalizeIdCompact(primaryNew)
      );
      resolvedOld = otherStrict[0] ?? '';
      if (!resolvedOld) {
        const otherLot = allDocWithLotTokens.filter(
          (t) => normalizeIdCompact(t) !== normalizeIdCompact(primaryNew)
        );
        resolvedOld = otherLot[0] ?? '';
      }
    }

    const evidenceParts = [
      foundOldCandidates[0]?.evidence,
      foundNewCandidates[0]?.evidence || foundHeaderCandidates[0]?.evidence,
    ].filter(Boolean);

    const oldPool =
      foundOldCandidates.length > 0
        ? foundOldCandidates.map((c) => c.value)
        : allDocWithLotTokens;

    return {
      documentSummary: `Bacaan teks PDF selesai untuk ${fileName} (${pageCount} muka surat, 0 kuota AI).`,
      matches: [
        {
          matchValue: resolvedOld,
          alternativeIdentifiers: buildAlternatives(resolvedOld, oldPool, [primaryNew]),
          newHakmilikId: primaryNew,
          evidence:
            evidenceParts.join(' · ') ||
            lines
              .slice(0, 3)
              .map((l) => l.plainText)
              .join(' | ')
              .slice(0, 180),
        },
      ],
      extractedCharCount: charCount,
      pageCount,
      rawTextPreview,
      candidateTokens: allDocWithLotTokens.slice(0, 20),
    };
  }

  // Strategy 3: No explicit Malay Old/New labels found — match against sample Sheet values, filename digits, or distinct Hakmilik tokens
  const candidatePool =
    allDocStrictTokens.length > 0 ? allDocStrictTokens : allDocWithLotTokens;

  const sampleCanonicalSet = new Set(
    sampleMatchValues.map((s) => canonicalizeTitleToken(s)).filter((s) => s.length >= 3)
  );
  const sampleCompactSet = new Set(
    sampleMatchValues.map((s) => normalizeIdCompact(s)).filter((s) => s.length >= 3)
  );
  const fileDigits = extractTrailingDigitsFromFileName(fileName);
  const fileBaseCompact = normalizeIdCompact(fileName.replace(/\.pdf$/i, ''));

  let inferredOld = '';
  let inferredNew = '';
  let matchedSample = false;

  if (candidatePool.length >= 1) {
    const matchedSampleToken = candidatePool.find((tok) => {
      const c = normalizeIdCompact(tok);
      const can = canonicalizeTitleToken(tok);
      return sampleCompactSet.has(c) || sampleCanonicalSet.has(can);
    });

    const matchedFileToken =
      !matchedSampleToken && (fileBaseCompact.length >= 3 || (fileDigits && fileDigits.length >= 2))
        ? candidatePool.find((tok) => {
            const c = normalizeIdCompact(tok);
            const tokDigits = tok.match(/(\d{2,10})$/)?.[1] ?? '';
            return (
              c === fileBaseCompact ||
              (fileDigits !== null && tokDigits === fileDigits)
            );
          })
        : undefined;

    const chosenOld = matchedSampleToken ?? matchedFileToken;
    if (chosenOld) {
      matchedSample = Boolean(matchedSampleToken);
      inferredOld = chosenOld;
      inferredNew =
        candidatePool.find((t) => normalizeIdCompact(t) !== normalizeIdCompact(chosenOld)) ?? '';
    } else if (candidatePool.length >= 2) {
      inferredOld = candidatePool[1];
      inferredNew = candidatePool[0];
    } else {
      inferredOld = candidatePool[0];
    }
  }

  const evidenceLines = lines
    .filter((l) => extractHakmilikTokens(l.plainText, { includeLotPt: true }).length > 0)
    .slice(0, 3)
    .map((l) => `m/s ${l.pageNumber}: ${l.plainText}`)
    .join(' · ');

  return {
    documentSummary:
      candidatePool.length > 0
        ? `Bacaan teks PDF menemui ${candidatePool.length} kod hakmilik dalam ${fileName} (0 kuota AI).`
        : `Teks PDF (${charCount} aksara) dibaca tetapi tiada kod hakmilik piawai ditemui dalam ${fileName}.`,
    matches: [
      {
        matchValue: inferredOld,
        alternativeIdentifiers: buildAlternatives(
          inferredOld,
          matchedSample ? [inferredOld] : allDocWithLotTokens,
          [inferredNew]
        ),
        newHakmilikId: inferredNew,
        evidence:
          evidenceLines.slice(0, 220) ||
          lines
            .slice(0, 3)
            .map((l) => l.plainText)
            .join(' | ')
            .slice(0, 220),
      },
    ],
    extractedCharCount: charCount,
    pageCount,
    rawTextPreview,
    candidateTokens: allDocWithLotTokens.slice(0, 20),
  };
}

export async function extractAppendRowsFromPdfBuffer(
  pdfBuffer: Buffer,
  fileName: string,
  columns: Array<{ name: string; description?: string; isSystem?: boolean }>
): Promise<{
  documentSummary: string;
  rows: Array<Record<string, string>>;
}> {
  const { lines, pageCount, charCount, alnumCount, readableRatio } =
    await extractStructuredPdfLines(pdfBuffer);

  assertReadablePdfText(alnumCount, charCount, readableRatio);

  const crossCheck = await extractCrossCheckFromPdfBuffer(pdfBuffer, fileName);
  const firstMatch = crossCheck.matches[0];
  const allText = lines.map((l) => l.plainText).join('\n');

  const extractByKeyword = (colName: string, description = ''): string => {
    const keyLow = `${colName} ${description}`.toLowerCase();

    if (
      keyLow.includes('lama') ||
      keyLow.includes('asal') ||
      keyLow.includes('terdahulu') ||
      keyLow.includes('bekas')
    ) {
      return firstMatch?.matchValue ?? '';
    }
    if (keyLow.includes('baru') || keyLow.includes('baharu') || keyLow.includes('sambungan')) {
      return firstMatch?.newHakmilikId ?? '';
    }
    if (keyLow.includes('hakmilik')) {
      return firstMatch?.newHakmilikId || firstMatch?.matchValue || '';
    }

    const cleanLabel = colName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const lineRe = new RegExp(`(?:^|\\|\\s*)${cleanLabel}\\s*[:\\-|]?\\s*(.+)$`, 'i');
    for (const line of lines) {
      const m = line.text.match(lineRe);
      if (m?.[1]) {
        const val = m[1].split('|')[0]?.trim();
        if (val) return val;
      }
    }

    if (keyLow.includes('lot') || keyLow.includes('pt')) {
      const m = allText.match(/\b(?:NO\.?\s*LOT|LOT|NO\.?\s*PT|PT)\s*[:\-]?\s*([A-Z0-9\/\-]+)/i);
      if (m?.[1]) return m[1];
    }
    if (keyLow.includes('mukim') || keyLow.includes('bandar') || keyLow.includes('pekan')) {
      const m = allText.match(/\b(?:MUKIM|BANDAR|PEKAN)\s*[:\-]?\s*([A-Z0-9\s\-]{2,40})/i);
      if (m?.[1]) return m[1].split('|')[0].trim();
    }
    if (keyLow.includes('daerah')) {
      const m = allText.match(/\bDAERAH\s*[:\-]?\s*([A-Z0-9\s\-]{2,40})/i);
      if (m?.[1]) return m[1].split('|')[0].trim();
    }
    if (keyLow.includes('negeri')) {
      const m = allText.match(/\bNEGERI\s*[:\-]?\s*([A-Z0-9\s\-]{2,40})/i);
      if (m?.[1]) return m[1].split('|')[0].trim();
    }
    if (keyLow.includes('ringkasan') || keyLow.includes('catatan') || keyLow.includes('bukti')) {
      return firstMatch?.evidence ?? '';
    }

    return '';
  };

  const record: Record<string, string> = {};
  for (const col of columns) {
    if (col.isSystem) continue;
    record[col.name] = extractByKeyword(col.name, col.description);
  }

  return {
    documentSummary: `Bacaan teks PDF selesai untuk ${fileName} (${pageCount} muka surat, 0 kuota AI).`,
    rows: [record],
  };
}
