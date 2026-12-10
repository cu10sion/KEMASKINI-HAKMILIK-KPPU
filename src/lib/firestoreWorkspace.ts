import {
  collection,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  writeBatch,
} from 'firebase/firestore';
import type {
  ColumnDefinition,
  CrossCheckRow,
  DriveFolder,
  ExtractedRow,
  ExtractionEngine,
  SyncMode,
} from '../types';
import { db, handleFirestoreError, OperationType } from './firebase';

export interface ProcessedPdfSyncRecord {
  id: string;
  name: string;
  folderId: string;
  extractedAt: string;
  reason?: 'extracted' | 'removed';
}

export interface WorkspaceConfigData {
  syncMode: SyncMode;
  extractionEngine: ExtractionEngine;
  matchColumnLetter: string;
  targetColumnLetter: string;
  skipExistingTarget: boolean;
  autoWatchEnabled: boolean;
  autoWriteTargetEnabled: boolean;
  pollIntervalSec: number;
  folder: DriveFolder | null;
  spreadsheetId: string | null;
  spreadsheetTitle: string | null;
  sheetTab: string | null;
  columns: ColumnDefinition[];
  customInstructions: string;
}

export interface LoadedCloudWorkspace {
  hasConfigDoc: boolean;
  config: WorkspaceConfigData | null;
  processedPdfMap: Record<string, ProcessedPdfSyncRecord>;
  processedPdfIds: Set<string>;
  crossCheckRows: CrossCheckRow[];
  existingCrossCheckKeys: Set<string>;
  syncedCrossCheckKeys: Set<string>;
  extractedRows: ExtractedRow[];
  existingExtractedKeys: Set<string>;
  syncedExtractedKeys: Set<string>;
}

const VALID_ID_REGEX = /^[a-zA-Z0-9_-]+$/;

function sanitizeFirestoreId(raw: string, prefix = 'id'): string {
  const cleaned = String(raw ?? '')
    .trim()
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .slice(0, 128);
  if (cleaned.length > 0 && VALID_ID_REGEX.test(cleaned)) {
    return cleaned;
  }
  return `${prefix}_${Date.now()}`;
}

function truncateStr(val: unknown, maxLen: number): string {
  return String(val ?? '').slice(0, maxLen);
}

function sanitizeColumnLetterValue(val: string, fallback: string): string {
  const clean = String(val ?? '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z]/g, '')
    .slice(0, 3);
  return clean || fallback;
}

function sanitizeColumnsForCloud(cols: ColumnDefinition[]): ColumnDefinition[] {
  return cols.slice(0, 30).map((c, idx) => ({
    id: truncateStr(c.id || `col_${idx + 1}`, 80),
    name: truncateStr(c.name || `Lajur ${idx + 1}`, 120),
    description: truncateStr(c.description || '', 300),
    systemKey: c.systemKey || 'none',
  }));
}

function sanitizeRowValuesMap(values: Record<string, string>): Record<string, string> {
  const out: Record<string, string> = {};
  const entries = Object.entries(values ?? {}).slice(0, 30);
  for (const [k, v] of entries) {
    const key = truncateStr(k, 120);
    if (!key) continue;
    out[key] = truncateStr(v, 1000);
  }
  return out;
}

function sanitizeRowNumber(rowNumber: number | null): number | null {
  if (rowNumber === null || typeof rowNumber !== 'number' || !Number.isFinite(rowNumber)) {
    return null;
  }
  const truncated = Math.trunc(rowNumber);
  if (truncated < 2 || truncated > 1000000) return null;
  return truncated;
}

export function buildWorkspaceConfigSignature(config: WorkspaceConfigData): string {
  return JSON.stringify({
    syncMode: config.syncMode,
    extractionEngine: config.extractionEngine,
    matchColumnLetter: sanitizeColumnLetterValue(config.matchColumnLetter, 'D'),
    targetColumnLetter: sanitizeColumnLetterValue(config.targetColumnLetter, 'U'),
    skipExistingTarget: config.skipExistingTarget,
    autoWatchEnabled: config.autoWatchEnabled,
    autoWriteTargetEnabled: config.autoWriteTargetEnabled,
    pollIntervalSec:
      config.pollIntervalSec === 15 || config.pollIntervalSec === 60
        ? config.pollIntervalSec
        : 30,
    folderId: config.folder?.id ?? '',
    folderName: config.folder?.name ?? '',
    spreadsheetId: config.spreadsheetId ?? '',
    spreadsheetTitle: config.spreadsheetTitle ?? '',
    sheetTab: config.sheetTab ?? '',
    customInstructions: truncateStr(config.customInstructions, 2000),
    columns: sanitizeColumnsForCloud(config.columns),
  });
}

export async function loadUserWorkspaceFromFirestore(
  uid: string
): Promise<LoadedCloudWorkspace> {
  const safeUid = sanitizeFirestoreId(uid, 'user');
  const configPath = `users/${safeUid}/workspaceConfig/default`;
  const processedPath = `users/${safeUid}/processedPdfs`;
  const crossCheckPath = `users/${safeUid}/crossCheckRows`;
  const extractedPath = `users/${safeUid}/extractedRows`;

  const configPromise = (async () => {
    try {
      return await getDoc(doc(db, 'users', safeUid, 'workspaceConfig', 'default'));
    } catch (error) {
      handleFirestoreError(error, OperationType.GET, configPath);
    }
  })();

  const processedPromise = (async () => {
    try {
      const q = query(
        collection(db, 'users', safeUid, 'processedPdfs'),
        where('ownerId', '==', safeUid),
        limit(500)
      );
      return await getDocs(q);
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, processedPath);
    }
  })();

  const crossCheckPromise = (async () => {
    try {
      const q = query(
        collection(db, 'users', safeUid, 'crossCheckRows'),
        where('ownerId', '==', safeUid),
        limit(500)
      );
      return await getDocs(q);
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, crossCheckPath);
    }
  })();

  const extractedPromise = (async () => {
    try {
      const q = query(
        collection(db, 'users', safeUid, 'extractedRows'),
        where('ownerId', '==', safeUid),
        limit(300)
      );
      return await getDocs(q);
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, extractedPath);
    }
  })();

  const [configSnap, processedSnap, crossCheckSnap, extractedSnap] = await Promise.all([
    configPromise,
    processedPromise,
    crossCheckPromise,
    extractedPromise,
  ]);

  let config: WorkspaceConfigData | null = null;
  if (configSnap.exists()) {
    const d = configSnap.data();
    const folderId = truncateStr(d.folderId, 200);
    const folderName = truncateStr(d.folderName, 300);
    config = {
      syncMode: d.syncMode === 'append' ? 'append' : 'crosscheck',
      extractionEngine: d.extractionEngine === 'gemini' ? 'gemini' : 'local',
      matchColumnLetter: sanitizeColumnLetterValue(String(d.matchColumnLetter ?? 'D'), 'D'),
      targetColumnLetter: sanitizeColumnLetterValue(String(d.targetColumnLetter ?? 'U'), 'U'),
      skipExistingTarget: Boolean(d.skipExistingTarget ?? true),
      autoWatchEnabled: Boolean(d.autoWatchEnabled ?? false),
      autoWriteTargetEnabled: Boolean(d.autoWriteTargetEnabled ?? false),
      pollIntervalSec:
        d.pollIntervalSec === 15 || d.pollIntervalSec === 60 ? d.pollIntervalSec : 30,
      folder: folderId ? { id: folderId, name: folderName || 'Folder Drive' } : null,
      spreadsheetId: truncateStr(d.spreadsheetId, 200) || null,
      spreadsheetTitle: truncateStr(d.spreadsheetTitle, 300) || null,
      sheetTab: truncateStr(d.sheetTab, 200) || null,
      columns: Array.isArray(d.columns)
        ? sanitizeColumnsForCloud(d.columns as ColumnDefinition[])
        : [],
      customInstructions: truncateStr(d.customInstructions, 2000),
    };
  }

  const processedPdfMap: Record<string, ProcessedPdfSyncRecord> = {};
  const processedPdfIds = new Set<string>();
  processedSnap.forEach((docSnap) => {
    const d = docSnap.data();
    const id = sanitizeFirestoreId(String(d.fileId ?? docSnap.id), 'pdf');
    processedPdfIds.add(id);
    processedPdfMap[id] = {
      id,
      name: truncateStr(d.name, 300) || 'dokumen.pdf',
      folderId: truncateStr(d.folderId, 200),
      extractedAt: truncateStr(d.extractedAt, 64) || new Date().toISOString(),
      reason: d.reason === 'removed' ? 'removed' : 'extracted',
    };
  });

  const crossCheckRows: CrossCheckRow[] = [];
  const existingCrossCheckKeys = new Set<string>();
  const syncedCrossCheckKeys = new Set<string>();
  crossCheckSnap.forEach((docSnap) => {
    const d = docSnap.data();
    const rowKey = sanitizeFirestoreId(String(d.rowKey ?? docSnap.id), 'cc');
    existingCrossCheckKeys.add(rowKey);
    const isSynced = Boolean(d.synced);
    if (isSynced) syncedCrossCheckKeys.add(rowKey);
    crossCheckRows.push({
      rowKey,
      fileId: sanitizeFirestoreId(String(d.fileId ?? ''), 'pdf'),
      fileName: truncateStr(d.fileName, 300) || 'dokumen.pdf',
      documentSummary: truncateStr(d.documentSummary, 1000),
      extractedMatchValue: truncateStr(d.extractedMatchValue, 200),
      alternativeIdentifiers: Array.isArray(d.alternativeIdentifiers)
        ? d.alternativeIdentifiers
            .slice(0, 15)
            .map((v) => truncateStr(v, 200))
            .filter(Boolean)
        : [],
      newHakmilikId: truncateStr(d.newHakmilikId, 200),
      evidence: truncateStr(d.evidence, 1000),
      extractionEngineUsed: d.extractionEngineUsed === 'gemini' ? 'gemini' : 'local',
      matchedSheetRowNumber:
        typeof d.matchedSheetRowNumber === 'number' ? d.matchedSheetRowNumber : null,
      matchedReason: truncateStr(d.matchedReason, 500),
      synced: isSynced,
    });
  });

  const extractedRows: ExtractedRow[] = [];
  const existingExtractedKeys = new Set<string>();
  const syncedExtractedKeys = new Set<string>();
  extractedSnap.forEach((docSnap) => {
    const d = docSnap.data();
    const rowKey = sanitizeFirestoreId(String(d.rowKey ?? docSnap.id), 'row');
    existingExtractedKeys.add(rowKey);
    const isSynced = Boolean(d.synced);
    if (isSynced) syncedExtractedKeys.add(rowKey);
    extractedRows.push({
      rowKey,
      fileId: sanitizeFirestoreId(String(d.fileId ?? 'manual'), 'pdf'),
      fileName: truncateStr(d.fileName, 300) || 'dokumen.pdf',
      documentSummary: truncateStr(d.documentSummary, 1000),
      values:
        d.values && typeof d.values === 'object'
          ? sanitizeRowValuesMap(d.values as Record<string, string>)
          : {},
      synced: isSynced,
    });
  });

  return {
    hasConfigDoc: configSnap.exists(),
    config,
    processedPdfMap,
    processedPdfIds,
    crossCheckRows,
    existingCrossCheckKeys,
    syncedCrossCheckKeys,
    extractedRows,
    existingExtractedKeys,
    syncedExtractedKeys,
  };
}

export async function saveWorkspaceConfigToFirestore(
  uid: string,
  config: WorkspaceConfigData,
  existsAlready: boolean
): Promise<boolean> {
  const safeUid = sanitizeFirestoreId(uid, 'user');
  const path = `users/${safeUid}/workspaceConfig/default`;
  const ref = doc(db, 'users', safeUid, 'workspaceConfig', 'default');

  const mutableFields = {
    syncMode: config.syncMode === 'append' ? 'append' : 'crosscheck',
    extractionEngine: config.extractionEngine === 'gemini' ? 'gemini' : 'local',
    matchColumnLetter: sanitizeColumnLetterValue(config.matchColumnLetter, 'D'),
    targetColumnLetter: sanitizeColumnLetterValue(config.targetColumnLetter, 'U'),
    skipExistingTarget: Boolean(config.skipExistingTarget),
    autoWatchEnabled: Boolean(config.autoWatchEnabled),
    autoWriteTargetEnabled: Boolean(config.autoWriteTargetEnabled),
    pollIntervalSec:
      config.pollIntervalSec === 15 || config.pollIntervalSec === 60
        ? config.pollIntervalSec
        : 30,
    folderId: truncateStr(config.folder?.id ?? '', 200),
    folderName: truncateStr(config.folder?.name ?? '', 300),
    spreadsheetId: truncateStr(config.spreadsheetId ?? '', 200),
    spreadsheetTitle: truncateStr(config.spreadsheetTitle ?? '', 300),
    sheetTab: truncateStr(config.sheetTab ?? '', 200),
    customInstructions: truncateStr(config.customInstructions ?? '', 2000),
    columns: sanitizeColumnsForCloud(config.columns),
    updatedAt: serverTimestamp(),
  };

  try {
    if (existsAlready) {
      await updateDoc(ref, mutableFields);
      return true;
    }
    await setDoc(ref, {
      ownerId: safeUid,
      ...mutableFields,
      createdAt: serverTimestamp(),
    });
    return true;
  } catch (error) {
    handleFirestoreError(error, existsAlready ? OperationType.UPDATE : OperationType.CREATE, path);
  }
}

export async function upsertProcessedPdfsToFirestore(
  uid: string,
  records: ProcessedPdfSyncRecord[],
  existingIds: Set<string>
): Promise<void> {
  if (records.length === 0) return;
  const safeUid = sanitizeFirestoreId(uid, 'user');
  const basePath = `users/${safeUid}/processedPdfs`;

  try {
    for (let i = 0; i < records.length; i += 400) {
      const chunk = records.slice(i, i + 400);
      const batch = writeBatch(db);
      const newlyAdded: string[] = [];

      for (const rec of chunk) {
        const safeFileId = sanitizeFirestoreId(rec.id, 'pdf');
        const ref = doc(db, 'users', safeUid, 'processedPdfs', safeFileId);
        const mutable = {
          name: truncateStr(rec.name, 300) || 'dokumen.pdf',
          folderId: truncateStr(rec.folderId, 200),
          reason: rec.reason === 'removed' ? 'removed' : 'extracted',
          extractedAt: truncateStr(rec.extractedAt, 64) || new Date().toISOString(),
          updatedAt: serverTimestamp(),
        };

        if (existingIds.has(safeFileId)) {
          batch.update(ref, mutable);
        } else {
          batch.set(ref, {
            ownerId: safeUid,
            fileId: safeFileId,
            ...mutable,
            createdAt: serverTimestamp(),
          });
          newlyAdded.push(safeFileId);
        }
      }

      await batch.commit();
      for (const id of newlyAdded) existingIds.add(id);
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, basePath);
  }
}

export async function deleteProcessedPdfsFromFirestore(
  uid: string,
  pdfIds: string[],
  existingIds: Set<string>
): Promise<void> {
  if (pdfIds.length === 0) return;
  const safeUid = sanitizeFirestoreId(uid, 'user');
  const basePath = `users/${safeUid}/processedPdfs`;

  try {
    for (let i = 0; i < pdfIds.length; i += 400) {
      const chunk = pdfIds.slice(i, i + 400);
      const batch = writeBatch(db);
      for (const rawId of chunk) {
        const safeId = sanitizeFirestoreId(rawId, 'pdf');
        batch.delete(doc(db, 'users', safeUid, 'processedPdfs', safeId));
      }
      await batch.commit();
      for (const rawId of chunk) {
        existingIds.delete(sanitizeFirestoreId(rawId, 'pdf'));
      }
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, basePath);
  }
}

export async function syncCrossCheckRowsToFirestore(
  uid: string,
  rowsToUpsert: CrossCheckRow[],
  rowKeysToDelete: string[],
  existingKeys: Set<string>,
  syncedKeys: Set<string>
): Promise<void> {
  const safeUid = sanitizeFirestoreId(uid, 'user');
  const basePath = `users/${safeUid}/crossCheckRows`;

  const ops: Array<() => void> = [];
  const batchPayloads: Array<{
    type: 'set' | 'update' | 'delete';
    key: string;
    row?: CrossCheckRow;
  }> = [];

  for (const key of rowKeysToDelete) {
    const safeKey = sanitizeFirestoreId(key, 'cc');
    if (!existingKeys.has(safeKey)) continue;
    batchPayloads.push({ type: 'delete', key: safeKey });
  }

  for (const row of rowsToUpsert) {
    const safeKey = sanitizeFirestoreId(row.rowKey, 'cc');
    if (syncedKeys.has(safeKey)) {
      // Terminal state locked: already synced rows cannot be mutated
      continue;
    }
    if (existingKeys.has(safeKey)) {
      batchPayloads.push({ type: 'update', key: safeKey, row });
    } else {
      batchPayloads.push({ type: 'set', key: safeKey, row });
    }
  }

  if (batchPayloads.length === 0) return;
  void ops;

  try {
    for (let i = 0; i < batchPayloads.length; i += 400) {
      const chunk = batchPayloads.slice(i, i + 400);
      const batch = writeBatch(db);

      for (const item of chunk) {
        const ref = doc(db, 'users', safeUid, 'crossCheckRows', item.key);
        if (item.type === 'delete') {
          batch.delete(ref);
          continue;
        }
        const row = item.row!;
        const sanitizedRowNum = sanitizeRowNumber(row.matchedSheetRowNumber);
        const sanitizedReason = truncateStr(row.matchedReason, 500);
        const sanitizedNewId = truncateStr(row.newHakmilikId, 200);
        const sanitizedOldId = truncateStr(row.extractedMatchValue, 200);
        const sanitizedAlts = (row.alternativeIdentifiers ?? [])
          .slice(0, 15)
          .map((a) => truncateStr(a, 200))
          .filter(Boolean);

        if (item.type === 'set') {
          batch.set(ref, {
            ownerId: safeUid,
            rowKey: item.key,
            fileId: sanitizeFirestoreId(row.fileId, 'pdf'),
            fileName: truncateStr(row.fileName, 300) || 'dokumen.pdf',
            documentSummary: truncateStr(row.documentSummary, 1000),
            extractedMatchValue: sanitizedOldId,
            alternativeIdentifiers: sanitizedAlts,
            newHakmilikId: sanitizedNewId,
            evidence: truncateStr(row.evidence, 1000),
            extractionEngineUsed: row.extractionEngineUsed === 'gemini' ? 'gemini' : 'local',
            matchedSheetRowNumber: sanitizedRowNum,
            matchedReason: sanitizedReason,
            synced: Boolean(row.synced),
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        } else if (row.synced) {
          // Action: markSynced
          batch.update(ref, {
            synced: true,
            matchedSheetRowNumber: sanitizedRowNum,
            matchedReason: sanitizedReason,
            updatedAt: serverTimestamp(),
          });
        } else {
          // Action: editMatch
          batch.update(ref, {
            extractedMatchValue: sanitizedOldId,
            alternativeIdentifiers: sanitizedAlts,
            newHakmilikId: sanitizedNewId,
            matchedSheetRowNumber: sanitizedRowNum,
            matchedReason: sanitizedReason,
            updatedAt: serverTimestamp(),
          });
        }
      }

      await batch.commit();

      for (const item of chunk) {
        if (item.type === 'delete') {
          existingKeys.delete(item.key);
          syncedKeys.delete(item.key);
        } else {
          existingKeys.add(item.key);
          if (item.row?.synced) {
            syncedKeys.add(item.key);
          }
        }
      }
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, basePath);
  }
}

export async function syncExtractedRowsToFirestore(
  uid: string,
  rowsToUpsert: ExtractedRow[],
  rowKeysToDelete: string[],
  existingKeys: Set<string>,
  syncedKeys: Set<string>
): Promise<void> {
  const safeUid = sanitizeFirestoreId(uid, 'user');
  const basePath = `users/${safeUid}/extractedRows`;

  const batchPayloads: Array<{
    type: 'set' | 'update' | 'delete';
    key: string;
    row?: ExtractedRow;
  }> = [];

  for (const key of rowKeysToDelete) {
    const safeKey = sanitizeFirestoreId(key, 'row');
    if (!existingKeys.has(safeKey)) continue;
    batchPayloads.push({ type: 'delete', key: safeKey });
  }

  for (const row of rowsToUpsert) {
    const safeKey = sanitizeFirestoreId(row.rowKey, 'row');
    if (syncedKeys.has(safeKey)) continue;
    if (existingKeys.has(safeKey)) {
      batchPayloads.push({ type: 'update', key: safeKey, row });
    } else {
      batchPayloads.push({ type: 'set', key: safeKey, row });
    }
  }

  if (batchPayloads.length === 0) return;

  try {
    for (let i = 0; i < batchPayloads.length; i += 400) {
      const chunk = batchPayloads.slice(i, i + 400);
      const batch = writeBatch(db);

      for (const item of chunk) {
        const ref = doc(db, 'users', safeUid, 'extractedRows', item.key);
        if (item.type === 'delete') {
          batch.delete(ref);
          continue;
        }
        const row = item.row!;
        const sanitizedValues = sanitizeRowValuesMap(row.values);

        if (item.type === 'set') {
          batch.set(ref, {
            ownerId: safeUid,
            rowKey: item.key,
            fileId: sanitizeFirestoreId(row.fileId || 'manual', 'pdf'),
            fileName: truncateStr(row.fileName, 300) || 'dokumen.pdf',
            documentSummary: truncateStr(row.documentSummary, 1000),
            values: sanitizedValues,
            synced: Boolean(row.synced),
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        } else if (row.synced) {
          batch.update(ref, {
            synced: true,
            updatedAt: serverTimestamp(),
          });
        } else {
          batch.update(ref, {
            values: sanitizedValues,
            updatedAt: serverTimestamp(),
          });
        }
      }

      await batch.commit();

      for (const item of chunk) {
        if (item.type === 'delete') {
          existingKeys.delete(item.key);
          syncedKeys.delete(item.key);
        } else {
          existingKeys.add(item.key);
          if (item.row?.synced) {
            syncedKeys.add(item.key);
          }
        }
      }
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, basePath);
  }
}
