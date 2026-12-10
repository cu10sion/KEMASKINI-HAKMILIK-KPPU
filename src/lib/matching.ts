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

/**
 * Normalizes Malaysian Land Title IDs (ID Hakmilik / e-Tanah UPI):
 * e.g. "010203GRN00012345" -> "GRN12345", "HS(M) 00456" -> "HSM456",
 * "GERAN 12345" -> "GRN12345", "PAJAKAN NEGERI 88" -> "PN88".
 */
export function canonicalizeHakmilikId(val: string): string {
  let upper = val.trim().toUpperCase();
  if (!upper) return '';

  upper = upper
    .replace(/\bGERAN\s+MUKIM\b/g, 'GM')
    .replace(/\bPAJAKAN\s+MUKIM\b/g, 'PM')
    .replace(/\bPAJAKAN\s+NEGERI\b/g, 'PN')
    .replace(/\bGERAN\b/g, 'GRN')
    .replace(/HS\s*\(\s*M\s*\)/g, 'HSM')
    .replace(/HS\s*\(\s*D\s*\)/g, 'HSD')
    .replace(/QT\s*\(\s*M\s*\)/g, 'QTM')
    .replace(/QT\s*\(\s*R\s*\)/g, 'QTR');

  const compact = upper.replace(/[^A-Z0-9]/g, '');

  // Match optional 6-digit UPI state/district/mukim prefix + title code + zero-padded number
  const upiMatch = compact.match(/^(?:\d{6})?(GRN|HSM|HSD|GM|PM|PN|QTM|QTR|CT|EMR)0*(\d+[A-Z0-9]*)$/);
  if (upiMatch) {
    return `${upiMatch[1]}${upiMatch[2]}`;
  }

  // Strip leading zeros on pure numeric sequences if length >= 2
  if (/^0+\d+$/.test(compact)) {
    return compact.replace(/^0+/, '') || '0';
  }

  return compact;
}

export interface SheetRowMatchResult {
  rowNumber: number | null;
  reason: string;
  isUnique: boolean;
}

export function findBestSheetRowMatch(
  oldHakmilikId: string,
  alternativeIdentifiers: string[],
  fileName: string,
  sheetRows: string[][],
  matchColIndex: number,
  matchColumnLetter: string
): SheetRowMatchResult {
  const primary = oldHakmilikId.trim();
  const alts = alternativeIdentifiers.map((c) => c.trim()).filter((c) => c.length > 0);

  const indexedRows = sheetRows
    .map((row, idx) => {
      const raw = String(row[matchColIndex] ?? '').trim();
      return {
        rowNumber: idx + 2,
        raw,
        normWs: normalizeWhitespace(raw),
        normCompact: normalizeIdentifier(raw),
        canonical: canonicalizeHakmilikId(raw),
      };
    })
    .filter((r) => r.raw.length > 0);

  if (indexedRows.length === 0) {
    return {
      rowNumber: null,
      reason: `Tiada data ID Hakmilik dalam Lajur ${matchColumnLetter} Google Sheet.`,
      isUnique: false,
    };
  }

  // 1. Exact whitespace-normalized match on primary ID Hakmilik Lama
  if (primary) {
    const primaryWs = normalizeWhitespace(primary);
    const exactHits = indexedRows.filter((r) => r.normWs === primaryWs);
    if (exactHits.length === 1) {
      return {
        rowNumber: exactHits[0].rowNumber,
        reason: `ID Hakmilik Lama sepadan dengan Lajur ${matchColumnLetter} (Baris ${exactHits[0].rowNumber})`,
        isUnique: true,
      };
    }
    if (exactHits.length > 1) {
      return {
        rowNumber: exactHits[0].rowNumber,
        reason: `Padanan berganda ditemui (dipilih Baris ${exactHits[0].rowNumber}; sila semak)`,
        isUnique: false,
      };
    }

    // 2. Compact alphanumeric match on primary ID Hakmilik Lama (ignores spaces, '-', '/')
    const primaryCompact = normalizeIdentifier(primary);
    if (primaryCompact.length >= 2) {
      const compactHits = indexedRows.filter((r) => r.normCompact === primaryCompact);
      if (compactHits.length >= 1) {
        return {
          rowNumber: compactHits[0].rowNumber,
          reason:
            compactHits.length === 1
              ? `ID Hakmilik Lama sepadan dengan Lajur ${matchColumnLetter} (Baris ${compactHits[0].rowNumber})`
              : `Padanan berganda ditemui (dipilih Baris ${compactHits[0].rowNumber}; sila semak)`,
          isUnique: compactHits.length === 1,
        };
      }
    }

    // 3. Canonical Malaysian Hakmilik ID match (handles UPI prefixes, zero-padding, HS(M)/GERAN)
    const primaryCanonical = canonicalizeHakmilikId(primary);
    if (primaryCanonical.length >= 3) {
      const canonicalHits = indexedRows.filter((r) => r.canonical === primaryCanonical);
      if (canonicalHits.length === 1) {
        return {
          rowNumber: canonicalHits[0].rowNumber,
          reason: `ID Hakmilik Lama sepadan (kanonik) di Lajur ${matchColumnLetter} (Baris ${canonicalHits[0].rowNumber})`,
          isUnique: true,
        };
      }
      if (canonicalHits.length > 1) {
        return {
          rowNumber: canonicalHits[0].rowNumber,
          reason: `Padanan kanonik berganda ditemui (dipilih Baris ${canonicalHits[0].rowNumber}; sila semak)`,
          isUnique: false,
        };
      }
    }
  }

  // 4. Exact, compact, or canonical match on alternative ID Hakmilik Lama formats
  for (const alt of alts) {
    const altWs = normalizeWhitespace(alt);
    const wsHits = indexedRows.filter((r) => r.normWs === altWs);
    if (wsHits.length === 1) {
      return {
        rowNumber: wsHits[0].rowNumber,
        reason: `Padanan format alternatif Lajur ${matchColumnLetter} (Baris ${wsHits[0].rowNumber})`,
        isUnique: true,
      };
    }

    const altCompact = normalizeIdentifier(alt);
    if (altCompact.length >= 3) {
      const compactHits = indexedRows.filter((r) => r.normCompact === altCompact);
      if (compactHits.length === 1) {
        return {
          rowNumber: compactHits[0].rowNumber,
          reason: `Padanan format alternatif Lajur ${matchColumnLetter} (Baris ${compactHits[0].rowNumber})`,
          isUnique: true,
        };
      }
    }

    const altCanonical = canonicalizeHakmilikId(alt);
    if (altCanonical.length >= 3) {
      const canonicalHits = indexedRows.filter((r) => r.canonical === altCanonical);
      if (canonicalHits.length === 1) {
        return {
          rowNumber: canonicalHits[0].rowNumber,
          reason: `Padanan format alternatif Lajur ${matchColumnLetter} (Baris ${canonicalHits[0].rowNumber})`,
          isUnique: true,
        };
      }
    }
  }

  // 5. Fallback: check PDF filename without extension if it matches an exact compact or canonical ID in Column D
  const baseName = fileName.replace(/\.pdf$/i, '');
  const fileCompact = normalizeIdentifier(baseName);
  const fileCanonical = canonicalizeHakmilikId(baseName);
  if (fileCompact.length >= 3) {
    const fileHits = indexedRows.filter(
      (r) => r.normCompact === fileCompact || (fileCanonical.length >= 3 && r.canonical === fileCanonical)
    );
    if (fileHits.length === 1) {
      return {
        rowNumber: fileHits[0].rowNumber,
        reason: `Nama fail PDF sepadan dengan Lajur ${matchColumnLetter} (Baris ${fileHits[0].rowNumber})`,
        isUnique: true,
      };
    }
  }

  return {
    rowNumber: null,
    reason: `ID Hakmilik Lama tidak ditemui di Lajur ${matchColumnLetter} — pilih baris secara manual jika perlu`,
    isUnique: false,
  };
}
