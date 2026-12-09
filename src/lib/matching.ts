export function normalizeIdentifier(val: string): string {
  return val
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

export function normalizeWhitespace(val: string): string {
  return val
    .trim()
    .toUpperCase()
    .replace(/\s+/g, ' ');
}

export interface SheetRowMatchResult {
  rowNumber: number | null;
  reason: string;
}

export function findBestSheetRowMatch(
  primaryValue: string,
  alternativeIdentifiers: string[],
  fileName: string,
  sheetRows: string[][],
  matchColIndex: number,
  matchColumnLetter: string
): SheetRowMatchResult {
  const candidates = [primaryValue, ...alternativeIdentifiers]
    .map((c) => c.trim())
    .filter((c) => c.length > 0);

  // Build normalized lookup of Sheet Column D rows (Sheet row numbers start at 2)
  const indexedRows = sheetRows
    .map((row, idx) => {
      const raw = String(row[matchColIndex] ?? '').trim();
      return {
        rowNumber: idx + 2,
        raw,
        normWs: normalizeWhitespace(raw),
        normCompact: normalizeIdentifier(raw),
      };
    })
    .filter((r) => r.raw.length > 0);

  if (indexedRows.length === 0) {
    return {
      rowNumber: null,
      reason: `Tiada data rujukan dalam Lajur ${matchColumnLetter} Google Sheet.`,
    };
  }

  // 1. Exact whitespace-normalized match
  for (const cand of candidates) {
    const candWs = normalizeWhitespace(cand);
    const hits = indexedRows.filter((r) => r.normWs === candWs);
    if (hits.length === 1) {
      return {
        rowNumber: hits[0].rowNumber,
        reason: `Padanan tepat Lajur ${matchColumnLetter} (Baris ${hits[0].rowNumber})`,
      };
    }
    if (hits.length > 1) {
      return {
        rowNumber: hits[0].rowNumber,
        reason: `Padanan berbilang ditemui (dipilih Baris ${hits[0].rowNumber}; sila semak)`,
      };
    }
  }

  // 2. Compact alphanumeric match (ignores '-', '/', spaces)
  for (const cand of candidates) {
    const candCompact = normalizeIdentifier(cand);
    if (candCompact.length < 2) continue;
    const hits = indexedRows.filter((r) => r.normCompact === candCompact);
    if (hits.length >= 1) {
      return {
        rowNumber: hits[0].rowNumber,
        reason:
          hits.length === 1
            ? `Padanan ternormal Lajur ${matchColumnLetter} (Baris ${hits[0].rowNumber})`
            : `Padanan berbilang ditemui (dipilih Baris ${hits[0].rowNumber}; sila semak)`,
      };
    }
  }

  // 3. Unambiguous substring match for sufficiently long identifiers (>= 4 chars)
  for (const cand of candidates) {
    const candCompact = normalizeIdentifier(cand);
    if (candCompact.length < 4) continue;
    const hits = indexedRows.filter(
      (r) =>
        r.normCompact.length >= 4 &&
        (r.normCompact.includes(candCompact) || candCompact.includes(r.normCompact))
    );
    if (hits.length === 1) {
      return {
        rowNumber: hits[0].rowNumber,
        reason: `Padanan separa unik Lajur ${matchColumnLetter} (Baris ${hits[0].rowNumber})`,
      };
    }
  }

  // 4. Fallback: check PDF filename without extension
  const baseName = fileName.replace(/\.pdf$/i, '');
  const fileCompact = normalizeIdentifier(baseName);
  if (fileCompact.length >= 4) {
    const hits = indexedRows.filter(
      (r) =>
        r.normCompact.length >= 4 &&
        (r.normCompact === fileCompact || fileCompact.includes(r.normCompact))
    );
    if (hits.length === 1) {
      return {
        rowNumber: hits[0].rowNumber,
        reason: `Padanan nama fail dengan Lajur ${matchColumnLetter} (Baris ${hits[0].rowNumber})`,
      };
    }
  }

  return {
    rowNumber: null,
    reason: `Tiada padanan automatik di Lajur ${matchColumnLetter} — pilih baris secara manual jika perlu`,
  };
}
