import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  CheckCircle2,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Loader2,
  LogOut,
  Pause,
  Play,
  Plus,
  RefreshCw,
  RotateCcw,
  Search,
  Sparkles,
  Table2,
  Trash2,
  AlertCircle,
  SlidersHorizontal,
  ArrowRight,
  ArrowLeftRight,
} from 'lucide-react';
import {
  clearAccessToken,
  getAccessToken,
  googleSignIn,
  initAuth,
  logout,
} from './lib/auth';
import {
  appendSheetRows,
  batchUpdateSheetCells,
  columnLetterToIndex,
  extractCrossCheckViaServer,
  extractDriveIdFromInput,
  extractPdfViaServer,
  GeminiRateLimitError,
  getDriveFolderMetadata,
  getSpreadsheetMetadata,
  GoogleAuthExpiredError,
  indexToColumnLetter,
  listFolderPdfs,
  readSheetValues,
  writeSheetHeaders,
} from './lib/googleApi';
import { findBestSheetRowMatch } from './lib/matching';
import {
  buildWorkspaceConfigSignature,
  deleteProcessedPdfsFromFirestore,
  loadUserWorkspaceFromFirestore,
  saveWorkspaceConfigToFirestore,
  syncCrossCheckRowsToFirestore,
  syncExtractedRowsToFirestore,
  upsertProcessedPdfsToFirestore,
  type WorkspaceConfigData,
} from './lib/firestoreWorkspace';
import {
  COLUMN_PRESETS,
  createColumnsFromHeaders,
  createColumnsFromPreset,
} from './data/presets';
import type {
  ColumnDefinition,
  CrossCheckRow,
  DriveFolder,
  DrivePdfFile,
  ExtractedRow,
  ExtractionEngine,
  ExtractionStatus,
  SpreadsheetMetadata,
  SyncMode,
} from './types';
import { GoogleSignInButton } from './components/GoogleSignInButton';
import { DriveFolderPickerModal } from './components/DriveFolderPickerModal';
import { SheetPickerModal } from './components/SheetPickerModal';
import {
  ConfirmSheetWriteModal,
  type CellUpdatePreviewItem,
} from './components/ConfirmSheetWriteModal';
import { ColumnConfigPanel } from './components/ColumnConfigPanel';

type WorkspaceSection = 'setup' | 'pdfs' | 'preview' | 'columns';
type PdfFilter = 'pending' | 'extracted' | 'in_sheet' | 'removed' | 'all';
type CrossCheckFilter = 'all' | 'ready' | 'unmatched' | 'filled';

const PREFS_STORAGE_KEY = 'kppu_pdf_sheets_prefs_v2';
const PROCESSED_PDFS_STORAGE_KEY = 'kppu_processed_pdfs_v1';
const PREVIEW_STORAGE_KEY = 'kppu_unsynced_preview_v1';

interface ProcessedPdfRecord {
  id: string;
  name: string;
  folderId: string;
  extractedAt: string;
  reason?: 'extracted' | 'removed';
}

interface SavedPrefs {
  syncMode?: SyncMode;
  extractionEngine?: ExtractionEngine;
  matchColumnLetter?: string;
  targetColumnLetter?: string;
  skipExistingTarget?: boolean;
  folder?: DriveFolder | null;
  spreadsheetId?: string | null;
  sheetTab?: string | null;
  columns?: ColumnDefinition[];
  customInstructions?: string;
  autoWatchEnabled?: boolean;
  autoWriteTargetEnabled?: boolean;
  pollIntervalSec?: number;
}

function loadSavedPrefs(): SavedPrefs {
  try {
    const raw = localStorage.getItem(PREFS_STORAGE_KEY);
    if (!raw) return {};
    return JSON.parse(raw) as SavedPrefs;
  } catch {
    return {};
  }
}

function loadProcessedPdfMap(): Record<string, ProcessedPdfRecord> {
  try {
    const raw = localStorage.getItem(PROCESSED_PDFS_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, ProcessedPdfRecord>;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function loadSavedPreview(): {
  crossCheckRows: CrossCheckRow[];
  extractedRows: ExtractedRow[];
} {
  try {
    const raw = localStorage.getItem(PREVIEW_STORAGE_KEY);
    if (!raw) return { crossCheckRows: [], extractedRows: [] };
    const parsed = JSON.parse(raw) as {
      crossCheckRows?: CrossCheckRow[];
      extractedRows?: ExtractedRow[];
    };
    return {
      crossCheckRows: Array.isArray(parsed.crossCheckRows) ? parsed.crossCheckRows : [],
      extractedRows: Array.isArray(parsed.extractedRows) ? parsed.extractedRows : [],
    };
  } catch {
    return { crossCheckRows: [], extractedRows: [] };
  }
}

function isQuotaOrRateLimitError(message: string): boolean {
  const low = message.toLowerCase();
  return (
    low.includes('429') ||
    low.includes('resource_exhausted') ||
    low.includes('quota') ||
    low.includes('rate limit') ||
    low.includes('terlalu banyak')
  );
}

function formatBytes(bytesStr?: string): string {
  const bytes = Number(bytesStr || 0);
  if (!bytes || Number.isNaN(bytes)) return '-';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatDateShort(iso?: string): string {
  if (!iso) return '-';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return '-';
  return d.toLocaleDateString('ms-MY', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
}

function sanitizeColumnLetter(val: string, fallback: string): string {
  const clean = val.trim().toUpperCase().replace(/[^A-Z]/g, '').slice(0, 3);
  return clean || fallback;
}

export default function App() {
  const initialPrefs = useMemo(() => loadSavedPrefs(), []);

  const initialPreview = useMemo(() => loadSavedPreview(), []);

  const [needsAuth, setNeedsAuth] = useState(true);
  const [authChecking, setAuthChecking] = useState(true);
  const [isLoggingIn, setIsLoggingIn] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [token, setToken] = useState<string | null>(null);
  const [authError, setAuthError] = useState<string | null>(null);

  const [activeSection, setActiveSection] = useState<WorkspaceSection>('setup');

  // Sync Mode, Extraction Engine (Default: local 0-quota) & Cross-Check Mapping (Default: D -> U)
  const [syncMode, setSyncMode] = useState<SyncMode>(initialPrefs.syncMode ?? 'crosscheck');
  const [extractionEngine, setExtractionEngine] = useState<ExtractionEngine>(
    initialPrefs.extractionEngine ?? 'local'
  );
  const [matchColumnLetter, setMatchColumnLetter] = useState<string>(
    initialPrefs.matchColumnLetter ?? 'D'
  );
  const [targetColumnLetter, setTargetColumnLetter] = useState<string>(
    initialPrefs.targetColumnLetter ?? 'U'
  );
  const [skipExistingTarget, setSkipExistingTarget] = useState<boolean>(
    initialPrefs.skipExistingTarget ?? true
  );

  // Drive source state
  const [selectedFolder, setSelectedFolder] = useState<DriveFolder | null>(
    initialPrefs.folder ?? null
  );
  const [folderUrlInput, setFolderUrlInput] = useState('');
  const [pdfs, setPdfs] = useState<DrivePdfFile[]>([]);
  const [loadingPdfs, setLoadingPdfs] = useState(false);
  const [selectedPdfIds, setSelectedPdfIds] = useState<Record<string, boolean>>({});
  const [pdfSearch, setPdfSearch] = useState('');
  const [pdfFilter, setPdfFilter] = useState<PdfFilter>('pending');

  // Persisted processed PDF history (extracted PDFs are automatically removed from active list)
  const [processedPdfMap, setProcessedPdfMap] = useState<Record<string, ProcessedPdfRecord>>(() =>
    loadProcessedPdfMap()
  );

  // Auto-watch folder & auto-extract new PDFs state
  const [autoWatchEnabled, setAutoWatchEnabled] = useState<boolean>(
    initialPrefs.autoWatchEnabled ?? false
  );
  const [autoWriteTargetEnabled, setAutoWriteTargetEnabled] = useState<boolean>(
    initialPrefs.autoWriteTargetEnabled ?? false
  );
  const [pollIntervalSec, setPollIntervalSec] = useState<number>(() => {
    const saved = initialPrefs.pollIntervalSec;
    return saved === 15 || saved === 30 || saved === 60 ? saved : 30;
  });
  const [isPollingFolder, setIsPollingFolder] = useState(false);
  const [lastFolderCheckAt, setLastFolderCheckAt] = useState<string | null>(null);
  const [autoWatchPausedReason, setAutoWatchPausedReason] = useState<string | null>(null);

  // Sheet target state
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetMetadata | null>(null);
  const [savedSpreadsheetId, setSavedSpreadsheetId] = useState<string | null>(
    initialPrefs.spreadsheetId ?? null
  );
  const [savedSheetTab, setSavedSheetTab] = useState<string | null>(
    initialPrefs.sheetTab ?? null
  );
  const [selectedTab, setSelectedTab] = useState<string>(initialPrefs.sheetTab ?? '');
  const [sheetUrlInput, setSheetUrlInput] = useState('');
  const [sheetHeaders, setSheetHeaders] = useState<string[]>([]);
  const [sheetRows, setSheetRows] = useState<string[][]>([]);
  const [loadingSheet, setLoadingSheet] = useState(false);
  const [sheetEmptyTargetOnly, setSheetEmptyTargetOnly] = useState(false);
  const [sheetSearch, setSheetSearch] = useState('');
  const [sheetPage, setSheetPage] = useState(1);

  // Column schema & instructions (for append mode + extra AI instructions)
  const [columns, setColumns] = useState<ColumnDefinition[]>(() =>
    initialPrefs.columns && initialPrefs.columns.length > 0
      ? initialPrefs.columns
      : createColumnsFromPreset(COLUMN_PRESETS[0])
  );
  const [customInstructions, setCustomInstructions] = useState<string>(
    initialPrefs.customInstructions ?? ''
  );

  // Extraction & preview state
  const [extractionStatusMap, setExtractionStatusMap] = useState<
    Record<string, ExtractionStatus>
  >({});
  const [crossCheckRows, setCrossCheckRows] = useState<CrossCheckRow[]>(
    initialPreview.crossCheckRows
  );
  const [crossCheckFilter, setCrossCheckFilter] = useState<CrossCheckFilter>('all');
  const [expandedTextRowKeys, setExpandedTextRowKeys] = useState<Record<string, boolean>>({});
  const [extractedRows, setExtractedRows] = useState<ExtractedRow[]>(
    initialPreview.extractedRows
  );
  const [batchProgress, setBatchProgress] = useState<{
    current: number;
    total: number;
    currentFileName: string;
    waitingSeconds?: number;
    statusText?: string;
  } | null>(null);
  const [previewMode, setPreviewMode] = useState<'new' | 'existing'>('new');

  // Modals & banners
  const [isFolderModalOpen, setIsFolderModalOpen] = useState(false);
  const [isSheetModalOpen, setIsSheetModalOpen] = useState(false);
  const [isConfirmWriteOpen, setIsConfirmWriteOpen] = useState(false);
  const [isWritingSheet, setIsWritingSheet] = useState(false);
  const [banner, setBanner] = useState<{
    type: 'success' | 'error' | 'info';
    text: string;
  } | null>(null);

  // Cloud Firestore sync & error propagation state
  const [cloudHydrated, setCloudHydrated] = useState(false);
  const [fatalFirestoreError, setFatalFirestoreError] = useState<Error | null>(null);

  // Concurrency & latest-state refs for background polling & cloud sync
  const isExtractingRef = useRef(false);
  const cancelBatchRef = useRef(false);
  const isPollingRef = useRef(false);
  const processedPdfMapRef = useRef(processedPdfMap);
  const extractionStatusMapRef = useRef(extractionStatusMap);
  const sheetRowsRef = useRef(sheetRows);
  const autoWriteTargetEnabledRef = useRef(autoWriteTargetEnabled);
  const spreadsheetRef = useRef(spreadsheet);
  const selectedTabRef = useRef(selectedTab);
  const loadedFolderIdRef = useRef<string | null>(null);
  const loadingSpreadsheetIdRef = useRef<string | null>(null);

  const hydratedUidRef = useRef<string | null>(null);
  const cloudConfigExistsRef = useRef(false);
  const lastSavedConfigSigRef = useRef<string | null>(null);
  const cloudProcessedIdsRef = useRef<Set<string>>(new Set());
  const lastProcessedSigsRef = useRef<Map<string, string>>(new Map());
  const cloudCrossCheckKeysRef = useRef<Set<string>>(new Set());
  const cloudSyncedCrossCheckKeysRef = useRef<Set<string>>(new Set());
  const lastCrossCheckSigsRef = useRef<Map<string, string>>(new Map());
  const cloudExtractedKeysRef = useRef<Set<string>>(new Set());
  const cloudSyncedExtractedKeysRef = useRef<Set<string>>(new Set());
  const lastExtractedSigsRef = useRef<Map<string, string>>(new Map());

  if (fatalFirestoreError) {
    throw fatalFirestoreError;
  }

  useEffect(() => {
    processedPdfMapRef.current = processedPdfMap;
  }, [processedPdfMap]);

  useEffect(() => {
    extractionStatusMapRef.current = extractionStatusMap;
  }, [extractionStatusMap]);

  useEffect(() => {
    sheetRowsRef.current = sheetRows;
  }, [sheetRows]);

  useEffect(() => {
    autoWriteTargetEnabledRef.current = autoWriteTargetEnabled;
  }, [autoWriteTargetEnabled]);

  useEffect(() => {
    spreadsheetRef.current = spreadsheet;
  }, [spreadsheet]);

  useEffect(() => {
    selectedTabRef.current = selectedTab;
  }, [selectedTab]);

  const matchColIndex = useMemo(
    () => columnLetterToIndex(matchColumnLetter),
    [matchColumnLetter]
  );
  const targetColIndex = useMemo(
    () => columnLetterToIndex(targetColumnLetter),
    [targetColumnLetter]
  );

  const matchColumnHeaderName = useMemo(
    () => sheetHeaders[matchColIndex] || `Lajur ${matchColumnLetter}`,
    [sheetHeaders, matchColIndex, matchColumnLetter]
  );

  const targetColumnHeaderName = useMemo(
    () => sheetHeaders[targetColIndex] || 'ID Hakmilik Baru',
    [sheetHeaders, targetColIndex]
  );

  // Persist non-sensitive workspace preferences locally as instant fallback cache
  useEffect(() => {
    try {
      const prefs: SavedPrefs = {
        syncMode,
        extractionEngine,
        matchColumnLetter,
        targetColumnLetter,
        skipExistingTarget,
        folder: selectedFolder,
        spreadsheetId: spreadsheet?.spreadsheetId ?? savedSpreadsheetId ?? null,
        sheetTab: selectedTab || savedSheetTab || null,
        columns,
        customInstructions,
        autoWatchEnabled,
        autoWriteTargetEnabled,
        pollIntervalSec,
      };
      localStorage.setItem(PREFS_STORAGE_KEY, JSON.stringify(prefs));
    } catch {
      // Ignore storage quota errors
    }
  }, [
    syncMode,
    extractionEngine,
    matchColumnLetter,
    targetColumnLetter,
    skipExistingTarget,
    selectedFolder,
    spreadsheet,
    savedSpreadsheetId,
    savedSheetTab,
    selectedTab,
    columns,
    customInstructions,
    autoWatchEnabled,
    autoWriteTargetEnabled,
    pollIntervalSec,
  ]);

  // Persist extracted PDF IDs so they remain hidden from active list after page reload
  useEffect(() => {
    try {
      localStorage.setItem(PROCESSED_PDFS_STORAGE_KEY, JSON.stringify(processedPdfMap));
    } catch {
      // Ignore storage quota errors
    }
  }, [processedPdfMap]);

  // Persist unsynced preview rows across reloads
  useEffect(() => {
    try {
      const payload = {
        crossCheckRows: crossCheckRows.filter((r) => !r.synced).slice(0, 500),
        extractedRows: extractedRows.filter((r) => !r.synced).slice(0, 500),
      };
      localStorage.setItem(PREVIEW_STORAGE_KEY, JSON.stringify(payload));
    } catch {
      // Ignore storage quota errors
    }
  }, [crossCheckRows, extractedRows]);

  const handleAuthExpired = useCallback(() => {
    clearAccessToken();
    setToken(null);
    setNeedsAuth(true);
    setAuthError('Sesi Google telah tamat tempoh. Sila log masuk semula untuk meneruskan.');
  }, []);

  useEffect(() => {
    const unsubscribe = initAuth(
      (authedUser, accessToken) => {
        setUser(authedUser);
        setToken(accessToken);
        setNeedsAuth(false);
        setAuthChecking(false);
      },
      (maybeUser) => {
        setUser(maybeUser);
        setToken(null);
        setNeedsAuth(true);
        setAuthChecking(false);
      }
    );
    return () => unsubscribe();
  }, []);

  const refreshPdfs = useCallback(
    async (folderId: string, activeToken: string) => {
      loadedFolderIdRef.current = folderId;
      setLoadingPdfs(true);
      try {
        const files = await listFolderPdfs(activeToken, folderId);
        setPdfs(files);
        setSelectedPdfIds({});
      } catch (err: unknown) {
        if (err instanceof GoogleAuthExpiredError) {
          handleAuthExpired();
          return;
        }
        setBanner({
          type: 'error',
          text: err instanceof Error ? err.message : 'Gagal memuatkan senarai PDF.',
        });
      } finally {
        setLoadingPdfs(false);
      }
    },
    [handleAuthExpired]
  );

  const refreshSheetTabData = useCallback(
    async (
      spreadsheetId: string,
      tabName: string,
      activeToken: string,
      syncHeadersIfPresent = false
    ) => {
      if (!spreadsheetId || !tabName) return;
      setLoadingSheet(true);
      try {
        const { headers, rows } = await readSheetValues(activeToken, spreadsheetId, tabName);
        setSheetHeaders(headers);
        setSheetRows(rows);
        if (syncHeadersIfPresent && headers.length > 0) {
          setColumns((prev) => createColumnsFromHeaders(headers, prev));
        }
      } catch (err: unknown) {
        if (err instanceof GoogleAuthExpiredError) {
          handleAuthExpired();
          return;
        }
        setBanner({
          type: 'error',
          text: err instanceof Error ? err.message : 'Gagal membaca kandungan Google Sheet.',
        });
      } finally {
        setLoadingSheet(false);
      }
    },
    [handleAuthExpired]
  );

  // Hydrate workspace config, processed PDFs, and preview rows from Firebase Firestore once per authenticated user
  useEffect(() => {
    const uid = user?.uid;
    if (!uid || !user?.emailVerified) return;
    if (hydratedUidRef.current === uid) return;

    let cancelled = false;
    void (async () => {
      try {
        const cloud = await loadUserWorkspaceFromFirestore(uid);
        if (cancelled) return;

        cloudConfigExistsRef.current = cloud.hasConfigDoc;
        cloudProcessedIdsRef.current = cloud.processedPdfIds;
        cloudCrossCheckKeysRef.current = cloud.existingCrossCheckKeys;
        cloudSyncedCrossCheckKeysRef.current = cloud.syncedCrossCheckKeys;
        cloudExtractedKeysRef.current = cloud.existingExtractedKeys;
        cloudSyncedExtractedKeysRef.current = cloud.syncedExtractedKeys;

        const buildProcessedSig = (r: ProcessedPdfRecord) =>
          JSON.stringify([r.name, r.folderId, r.reason ?? 'extracted', r.extractedAt]);
        const buildCrossCheckSig = (r: CrossCheckRow) =>
          JSON.stringify([
            r.fileId,
            r.fileName,
            r.documentSummary,
            r.extractedMatchValue,
            r.alternativeIdentifiers,
            r.newHakmilikId,
            r.evidence,
            r.extractionEngineUsed ?? 'local',
            r.matchedSheetRowNumber,
            r.matchedReason,
            r.synced,
          ]);
        const buildExtractedSig = (r: ExtractedRow) =>
          JSON.stringify([r.fileId, r.fileName, r.documentSummary, r.values, r.synced]);

        if (cloud.hasConfigDoc && cloud.config) {
          const cfg = cloud.config;
          lastSavedConfigSigRef.current = buildWorkspaceConfigSignature(cfg);

          setSyncMode(cfg.syncMode);
          setExtractionEngine(cfg.extractionEngine);
          setMatchColumnLetter(cfg.matchColumnLetter);
          setTargetColumnLetter(cfg.targetColumnLetter);
          setSkipExistingTarget(cfg.skipExistingTarget);
          setAutoWatchEnabled(cfg.autoWatchEnabled);
          setAutoWriteTargetEnabled(cfg.autoWriteTargetEnabled);
          setPollIntervalSec(cfg.pollIntervalSec);
          setSelectedFolder(cfg.folder);
          setSavedSpreadsheetId(cfg.spreadsheetId);
          setSavedSheetTab(cfg.sheetTab);
          if (cfg.sheetTab) setSelectedTab(cfg.sheetTab);
          if (cfg.columns.length > 0) setColumns(cfg.columns);
          setCustomInstructions(cfg.customInstructions);

          const pSigs = new Map<string, string>();
          for (const [k, v] of Object.entries(cloud.processedPdfMap)) {
            pSigs.set(k, buildProcessedSig(v));
          }
          lastProcessedSigsRef.current = pSigs;
          setProcessedPdfMap(cloud.processedPdfMap);

          const ccSigs = new Map<string, string>();
          for (const r of cloud.crossCheckRows) {
            ccSigs.set(r.rowKey, buildCrossCheckSig(r));
          }
          lastCrossCheckSigsRef.current = ccSigs;
          setCrossCheckRows((prev) => {
            const localMetaByKey = new Map(
              prev.map((r) => [
                r.rowKey,
                { rawTextPreview: r.rawTextPreview, candidateTokens: r.candidateTokens },
              ])
            );
            return cloud.crossCheckRows.map((r) => {
              const meta = localMetaByKey.get(r.rowKey);
              return meta ? { ...r, ...meta } : r;
            });
          });

          const exSigs = new Map<string, string>();
          for (const r of cloud.extractedRows) {
            exSigs.set(r.rowKey, buildExtractedSig(r));
          }
          lastExtractedSigsRef.current = exSigs;
          setExtractedRows(cloud.extractedRows);
        } else {
          // First-time cloud setup for this user: seed Firestore once with current local preferences & rows
          const initialConfig: WorkspaceConfigData = {
            syncMode,
            extractionEngine,
            matchColumnLetter,
            targetColumnLetter,
            skipExistingTarget,
            autoWatchEnabled,
            autoWriteTargetEnabled,
            pollIntervalSec,
            folder: selectedFolder,
            spreadsheetId: spreadsheet?.spreadsheetId ?? savedSpreadsheetId ?? null,
            spreadsheetTitle: spreadsheet?.title ?? null,
            sheetTab: selectedTab || savedSheetTab || null,
            columns,
            customInstructions,
          };
          await saveWorkspaceConfigToFirestore(uid, initialConfig, false);
          if (cancelled) return;
          cloudConfigExistsRef.current = true;
          lastSavedConfigSigRef.current = buildWorkspaceConfigSignature(initialConfig);

          const localProcessedList = Object.values(processedPdfMapRef.current).slice(0, 500);
          if (localProcessedList.length > 0) {
            await upsertProcessedPdfsToFirestore(uid, localProcessedList, cloudProcessedIdsRef.current);
            if (cancelled) return;
            const pSigs = new Map<string, string>();
            for (const r of localProcessedList) pSigs.set(r.id, buildProcessedSig(r));
            lastProcessedSigsRef.current = pSigs;
          }

          if (crossCheckRows.length > 0) {
            const initialCc = crossCheckRows.slice(0, 500);
            await syncCrossCheckRowsToFirestore(
              uid,
              initialCc,
              [],
              cloudCrossCheckKeysRef.current,
              cloudSyncedCrossCheckKeysRef.current
            );
            if (cancelled) return;
            const ccSigs = new Map<string, string>();
            for (const r of initialCc) ccSigs.set(r.rowKey, buildCrossCheckSig(r));
            lastCrossCheckSigsRef.current = ccSigs;
          }

          if (extractedRows.length > 0) {
            const initialEx = extractedRows.slice(0, 300);
            await syncExtractedRowsToFirestore(
              uid,
              initialEx,
              [],
              cloudExtractedKeysRef.current,
              cloudSyncedExtractedKeysRef.current
            );
            if (cancelled) return;
            const exSigs = new Map<string, string>();
            for (const r of initialEx) exSigs.set(r.rowKey, buildExtractedSig(r));
            lastExtractedSigsRef.current = exSigs;
          }
        }

        hydratedUidRef.current = uid;
        setCloudHydrated(true);
      } catch (err: unknown) {
        if (!cancelled) {
          setFatalFirestoreError(err instanceof Error ? err : new Error(String(err)));
        }
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [user?.uid, user?.emailVerified]);

  // Debounced WorkspaceConfig sync to Firestore (>= 1.2s, skips no-op writes)
  useEffect(() => {
    const uid = user?.uid;
    if (!uid || !user?.emailVerified || !cloudHydrated || hydratedUidRef.current !== uid) return;

    const currentConfig: WorkspaceConfigData = {
      syncMode,
      extractionEngine,
      matchColumnLetter,
      targetColumnLetter,
      skipExistingTarget,
      autoWatchEnabled,
      autoWriteTargetEnabled,
      pollIntervalSec,
      folder: selectedFolder,
      spreadsheetId: spreadsheet?.spreadsheetId ?? savedSpreadsheetId ?? null,
      spreadsheetTitle: spreadsheet?.title ?? null,
      sheetTab: selectedTab || savedSheetTab || null,
      columns,
      customInstructions,
    };

    const sig = buildWorkspaceConfigSignature(currentConfig);
    if (sig === lastSavedConfigSigRef.current) return;

    const timerId = window.setTimeout(() => {
      void (async () => {
        try {
          await saveWorkspaceConfigToFirestore(uid, currentConfig, cloudConfigExistsRef.current);
          cloudConfigExistsRef.current = true;
          lastSavedConfigSigRef.current = sig;
        } catch (err: unknown) {
          setFatalFirestoreError(err instanceof Error ? err : new Error(String(err)));
        }
      })();
    }, 1200);

    return () => window.clearTimeout(timerId);
  }, [
    user?.uid,
    user?.emailVerified,
    cloudHydrated,
    syncMode,
    extractionEngine,
    matchColumnLetter,
    targetColumnLetter,
    skipExistingTarget,
    autoWatchEnabled,
    autoWriteTargetEnabled,
    pollIntervalSec,
    selectedFolder,
    spreadsheet?.spreadsheetId,
    spreadsheet?.title,
    savedSpreadsheetId,
    savedSheetTab,
    selectedTab,
    columns,
    customInstructions,
  ]);

  // Debounced Processed PDFs sync to Firestore
  useEffect(() => {
    const uid = user?.uid;
    if (!uid || !user?.emailVerified || !cloudHydrated || hydratedUidRef.current !== uid) return;

    const buildSig = (r: ProcessedPdfRecord) =>
      JSON.stringify([r.name, r.folderId, r.reason ?? 'extracted', r.extractedAt]);

    const toUpsert: ProcessedPdfRecord[] = [];
    const nextSigs = new Map<string, string>();
    for (const [id, rec] of Object.entries(processedPdfMap)) {
      const sig = buildSig(rec);
      nextSigs.set(id, sig);
      if (lastProcessedSigsRef.current.get(id) !== sig) {
        toUpsert.push(rec);
      }
    }

    const toDelete: string[] = [];
    for (const prevId of lastProcessedSigsRef.current.keys()) {
      if (!processedPdfMap[prevId]) {
        toDelete.push(prevId);
      }
    }

    if (toUpsert.length === 0 && toDelete.length === 0) return;

    const timerId = window.setTimeout(() => {
      void (async () => {
        try {
          if (toUpsert.length > 0) {
            await upsertProcessedPdfsToFirestore(uid, toUpsert, cloudProcessedIdsRef.current);
          }
          if (toDelete.length > 0) {
            await deleteProcessedPdfsFromFirestore(uid, toDelete, cloudProcessedIdsRef.current);
          }
          lastProcessedSigsRef.current = nextSigs;
        } catch (err: unknown) {
          setFatalFirestoreError(err instanceof Error ? err : new Error(String(err)));
        }
      })();
    }, 600);

    return () => window.clearTimeout(timerId);
  }, [user?.uid, user?.emailVerified, cloudHydrated, processedPdfMap]);

  // Debounced Cross-Check Rows sync to Firestore (>= 1s to avoid writes on keystrokes)
  useEffect(() => {
    const uid = user?.uid;
    if (!uid || !user?.emailVerified || !cloudHydrated || hydratedUidRef.current !== uid) return;

    const buildSig = (r: CrossCheckRow) =>
      JSON.stringify([
        r.fileId,
        r.fileName,
        r.documentSummary,
        r.extractedMatchValue,
        r.alternativeIdentifiers,
        r.newHakmilikId,
        r.evidence,
        r.extractionEngineUsed ?? 'local',
        r.matchedSheetRowNumber,
        r.matchedReason,
        r.synced,
      ]);

    const toUpsert: CrossCheckRow[] = [];
    const nextSigs = new Map<string, string>();
    const activeKeys = new Set<string>();
    for (const row of crossCheckRows.slice(0, 500)) {
      activeKeys.add(row.rowKey);
      const sig = buildSig(row);
      nextSigs.set(row.rowKey, sig);
      if (lastCrossCheckSigsRef.current.get(row.rowKey) !== sig) {
        toUpsert.push(row);
      }
    }

    const toDelete: string[] = [];
    for (const prevKey of lastCrossCheckSigsRef.current.keys()) {
      if (!activeKeys.has(prevKey)) {
        toDelete.push(prevKey);
      }
    }

    if (toUpsert.length === 0 && toDelete.length === 0) return;

    const timerId = window.setTimeout(() => {
      void (async () => {
        try {
          await syncCrossCheckRowsToFirestore(
            uid,
            toUpsert,
            toDelete,
            cloudCrossCheckKeysRef.current,
            cloudSyncedCrossCheckKeysRef.current
          );
          lastCrossCheckSigsRef.current = nextSigs;
        } catch (err: unknown) {
          setFatalFirestoreError(err instanceof Error ? err : new Error(String(err)));
        }
      })();
    }, 1000);

    return () => window.clearTimeout(timerId);
  }, [user?.uid, user?.emailVerified, cloudHydrated, crossCheckRows]);

  // Debounced Extracted Rows (Append mode) sync to Firestore
  useEffect(() => {
    const uid = user?.uid;
    if (!uid || !user?.emailVerified || !cloudHydrated || hydratedUidRef.current !== uid) return;

    const buildSig = (r: ExtractedRow) =>
      JSON.stringify([r.fileId, r.fileName, r.documentSummary, r.values, r.synced]);

    const toUpsert: ExtractedRow[] = [];
    const nextSigs = new Map<string, string>();
    const activeKeys = new Set<string>();
    for (const row of extractedRows.slice(0, 300)) {
      activeKeys.add(row.rowKey);
      const sig = buildSig(row);
      nextSigs.set(row.rowKey, sig);
      if (lastExtractedSigsRef.current.get(row.rowKey) !== sig) {
        toUpsert.push(row);
      }
    }

    const toDelete: string[] = [];
    for (const prevKey of lastExtractedSigsRef.current.keys()) {
      if (!activeKeys.has(prevKey)) {
        toDelete.push(prevKey);
      }
    }

    if (toUpsert.length === 0 && toDelete.length === 0) return;

    const timerId = window.setTimeout(() => {
      void (async () => {
        try {
          await syncExtractedRowsToFirestore(
            uid,
            toUpsert,
            toDelete,
            cloudExtractedKeysRef.current,
            cloudSyncedExtractedKeysRef.current
          );
          lastExtractedSigsRef.current = nextSigs;
        } catch (err: unknown) {
          setFatalFirestoreError(err instanceof Error ? err : new Error(String(err)));
        }
      })();
    }, 1000);

    return () => window.clearTimeout(timerId);
  }, [user?.uid, user?.emailVerified, cloudHydrated, extractedRows]);

  // Restore saved folder and spreadsheet metadata after login or cloud hydration
  useEffect(() => {
    if (!token) return;
    if (selectedFolder?.id && loadedFolderIdRef.current !== selectedFolder.id) {
      void refreshPdfs(selectedFolder.id, token);
    }
    const targetSpreadsheetId = spreadsheet?.spreadsheetId ?? savedSpreadsheetId;
    if (
      targetSpreadsheetId &&
      spreadsheet?.spreadsheetId !== targetSpreadsheetId &&
      loadingSpreadsheetIdRef.current !== targetSpreadsheetId
    ) {
      loadingSpreadsheetIdRef.current = targetSpreadsheetId;
      void (async () => {
        try {
          const meta = await getSpreadsheetMetadata(token, targetSpreadsheetId);
          setSpreadsheet(meta);
          const preferredTab = savedSheetTab || selectedTab;
          const tab =
            meta.sheets.find((s) => s.title === preferredTab)?.title ??
            meta.sheets[0]?.title ??
            '';
          setSelectedTab(tab);
          if (tab) {
            await refreshSheetTabData(meta.spreadsheetId, tab, token, false);
          }
        } catch {
          // Saved spreadsheet might no longer be accessible
        } finally {
          if (loadingSpreadsheetIdRef.current === targetSpreadsheetId) {
            loadingSpreadsheetIdRef.current = null;
          }
        }
      })();
    }
  }, [
    token,
    selectedFolder?.id,
    savedSpreadsheetId,
    savedSheetTab,
    spreadsheet?.spreadsheetId,
    selectedTab,
    refreshPdfs,
    refreshSheetTabData,
  ]);

  // Re-run matching automatically if sheetRows or matchColIndex updates on unsynced cross-check rows
  useEffect(() => {
    if (sheetRows.length === 0) return;
    setCrossCheckRows((prev) =>
      prev.map((item) => {
        if (item.synced || item.matchedSheetRowNumber !== null) return item;
        const match = findBestSheetRowMatch(
          item.extractedMatchValue,
          item.alternativeIdentifiers,
          item.fileName,
          sheetRows,
          matchColIndex,
          matchColumnLetter
        );
        if (match.rowNumber === null) return item;
        return {
          ...item,
          matchedSheetRowNumber: match.rowNumber,
          matchedReason: match.reason,
        };
      })
    );
  }, [sheetRows, matchColIndex, matchColumnLetter]);

  const handleLogin = async () => {
    setIsLoggingIn(true);
    setAuthError(null);
    try {
      const result = await googleSignIn();
      setUser(result.user);
      setToken(result.accessToken);
      setNeedsAuth(false);
    } catch (err: unknown) {
      setAuthError(
        err instanceof Error
          ? err.message
          : 'Log masuk dibatalkan atau gagal. Sila cuba lagi.'
      );
    } finally {
      setIsLoggingIn(false);
    }
  };

  const handleLogout = async () => {
    await logout();
    hydratedUidRef.current = null;
    cloudConfigExistsRef.current = false;
    lastSavedConfigSigRef.current = null;
    cloudProcessedIdsRef.current = new Set();
    lastProcessedSigsRef.current = new Map();
    cloudCrossCheckKeysRef.current = new Set();
    cloudSyncedCrossCheckKeysRef.current = new Set();
    lastCrossCheckSigsRef.current = new Map();
    cloudExtractedKeysRef.current = new Set();
    cloudSyncedExtractedKeysRef.current = new Set();
    lastExtractedSigsRef.current = new Map();
    loadedFolderIdRef.current = null;
    loadingSpreadsheetIdRef.current = null;
    setCloudHydrated(false);
    setToken(null);
    setUser(null);
    setNeedsAuth(true);
    setBanner(null);
  };

  const handleSelectFolder = async (folder: DriveFolder) => {
    setSelectedFolder(folder);
    setBanner(null);
    if (token) {
      await refreshPdfs(folder.id, token);
    }
  };

  const handleQuickFolderSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!token) return;
    const id = extractDriveIdFromInput(folderUrlInput);
    if (!id) {
      setBanner({ type: 'error', text: 'Sila masukkan pautan atau ID folder yang sah.' });
      return;
    }
    setLoadingPdfs(true);
    try {
      const folder = await getDriveFolderMetadata(token, id);
      setFolderUrlInput('');
      await handleSelectFolder(folder);
    } catch (err: unknown) {
      if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
        return;
      }
      setBanner({
        type: 'error',
        text: err instanceof Error ? err.message : 'Folder tidak ditemui.',
      });
      setLoadingPdfs(false);
    }
  };

  const handleSelectSpreadsheet = async (meta: SpreadsheetMetadata) => {
    setSpreadsheet(meta);
    setSavedSpreadsheetId(meta.spreadsheetId);
    const defaultTab = meta.sheets[0]?.title ?? '';
    setSelectedTab(defaultTab);
    setSavedSheetTab(defaultTab || null);
    setBanner(null);
    if (token && defaultTab) {
      await refreshSheetTabData(meta.spreadsheetId, defaultTab, token, true);
    }
  };

  const handleQuickSheetSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!token) return;
    const id = extractDriveIdFromInput(sheetUrlInput);
    if (!id) {
      setBanner({ type: 'error', text: 'Sila masukkan pautan atau ID Google Sheet yang sah.' });
      return;
    }
    setLoadingSheet(true);
    try {
      const meta = await getSpreadsheetMetadata(token, id);
      setSheetUrlInput('');
      await handleSelectSpreadsheet(meta);
    } catch (err: unknown) {
      if (err instanceof GoogleAuthExpiredError) {
        handleAuthExpired();
        return;
      }
      setBanner({
        type: 'error',
        text: err instanceof Error ? err.message : 'Google Sheet tidak ditemui.',
      });
      setLoadingSheet(false);
    }
  };

  const handleChangeTab = async (newTab: string) => {
    setSelectedTab(newTab);
    setSavedSheetTab(newTab || null);
    if (token && spreadsheet) {
      await refreshSheetTabData(spreadsheet.spreadsheetId, newTab, token, true);
    }
  };

  // Options for manual Sheet row dropdown in Cross-Check mode
  const sheetRowOptions = useMemo(() => {
    return sheetRows.map((row, idx) => ({
      rowNumber: idx + 2,
      matchVal: String(row[matchColIndex] ?? '').trim(),
      targetVal: String(row[targetColIndex] ?? '').trim(),
    }));
  }, [sheetRows, matchColIndex, targetColIndex]);

  const emptyTargetRowCount = useMemo(
    () =>
      sheetRows.filter(
        (r) => String(r[matchColIndex] ?? '').trim().length > 0 && !String(r[targetColIndex] ?? '').trim()
      ).length,
    [sheetRows, matchColIndex, targetColIndex]
  );

  // Duplicate detection for append mode
  const { existingFileIds, existingFileNames } = useMemo(() => {
    const idSet = new Set<string>();
    const nameSet = new Set<string>();

    const fileIdColIdx = sheetHeaders.findIndex((h) => {
      const low = h.trim().toLowerCase();
      return (
        low === 'id fail drive' ||
        low === 'drive file id' ||
        low === 'file id' ||
        low === 'id fail'
      );
    });

    const fileNameColIdx = sheetHeaders.findIndex((h) => {
      const low = h.trim().toLowerCase();
      return (
        low === 'nama fail pdf' ||
        low === 'nama fail' ||
        low === 'file name' ||
        low === 'filename' ||
        low === 'sumber fail'
      );
    });

    for (const row of sheetRows) {
      if (fileIdColIdx >= 0 && row[fileIdColIdx]?.trim()) {
        idSet.add(row[fileIdColIdx].trim());
      }
      if (fileNameColIdx >= 0 && row[fileNameColIdx]?.trim()) {
        nameSet.add(row[fileNameColIdx].trim().toLowerCase());
      }
    }

    return { existingFileIds: idSet, existingFileNames: nameSet };
  }, [sheetHeaders, sheetRows]);

  const isPdfAlreadyCompleted = useCallback(
    (pdf: DrivePdfFile) => {
      if (syncMode === 'append') {
        return existingFileIds.has(pdf.id) || existingFileNames.has(pdf.name.trim().toLowerCase());
      }
      // In crosscheck mode, check if this PDF has synced rows
      return crossCheckRows.some((r) => r.fileId === pdf.id && r.synced);
    },
    [syncMode, existingFileIds, existingFileNames, crossCheckRows]
  );

  const isPdfRemoved = useCallback(
    (pdf: DrivePdfFile) => processedPdfMap[pdf.id]?.reason === 'removed',
    [processedPdfMap]
  );

  const isPdfExtracted = useCallback(
    (pdf: DrivePdfFile) =>
      (Boolean(processedPdfMap[pdf.id]) && processedPdfMap[pdf.id]?.reason !== 'removed') ||
      extractionStatusMap[pdf.id]?.state === 'done',
    [processedPdfMap, extractionStatusMap]
  );

  const pendingPdfs = useMemo(
    () =>
      pdfs.filter(
        (pdf) => !isPdfAlreadyCompleted(pdf) && !isPdfExtracted(pdf) && !isPdfRemoved(pdf)
      ),
    [pdfs, isPdfAlreadyCompleted, isPdfExtracted, isPdfRemoved]
  );

  const extractedPdfsCount = useMemo(
    () => pdfs.filter((pdf) => isPdfExtracted(pdf)).length,
    [pdfs, isPdfExtracted]
  );

  const removedPdfsCount = useMemo(
    () => pdfs.filter((pdf) => isPdfRemoved(pdf)).length,
    [pdfs, isPdfRemoved]
  );

  const inSheetPdfsCount = useMemo(
    () => pdfs.filter((pdf) => isPdfAlreadyCompleted(pdf)).length,
    [pdfs, isPdfAlreadyCompleted]
  );

  const filteredPdfs = useMemo(() => {
    return pdfs.filter((pdf) => {
      if (pdfSearch.trim()) {
        const q = pdfSearch.trim().toLowerCase();
        if (!pdf.name.toLowerCase().includes(q)) return false;
      }
      const inSheet = isPdfAlreadyCompleted(pdf);
      const extracted = isPdfExtracted(pdf);
      const removed = isPdfRemoved(pdf);
      if (pdfFilter === 'in_sheet') return inSheet;
      if (pdfFilter === 'extracted') return extracted;
      if (pdfFilter === 'removed') return removed;
      if (pdfFilter === 'pending') return !inSheet && !extracted && !removed;
      return true;
    });
  }, [pdfs, pdfSearch, pdfFilter, isPdfAlreadyCompleted, isPdfExtracted, isPdfRemoved]);

  const selectedPdfList = useMemo(
    () => pdfs.filter((p) => selectedPdfIds[p.id]),
    [pdfs, selectedPdfIds]
  );

  const unsyncedAppendRows = useMemo(
    () => extractedRows.filter((r) => !r.synced),
    [extractedRows]
  );

  const unsyncedCrossCheckRows = useMemo(
    () => crossCheckRows.filter((r) => !r.synced),
    [crossCheckRows]
  );

  const readyCrossCheckUpdates: CellUpdatePreviewItem[] = useMemo(() => {
    const items: CellUpdatePreviewItem[] = [];
    const seenCells = new Set<string>();

    for (const row of unsyncedCrossCheckRows) {
      if (row.matchedSheetRowNumber === null) continue;
      const newVal = row.newHakmilikId.trim();
      if (!newVal) continue;

      const sheetArrIdx = row.matchedSheetRowNumber - 2;
      const sheetRow = sheetRows[sheetArrIdx] ?? [];
      const currentTargetVal = String(sheetRow[targetColIndex] ?? '').trim();
      const matchVal = String(sheetRow[matchColIndex] ?? '').trim();

      if (skipExistingTarget && currentTargetVal.length > 0) continue;

      const cellA1 = `${targetColumnLetter}${row.matchedSheetRowNumber}`;
      if (seenCells.has(cellA1)) continue;
      seenCells.add(cellA1);

      items.push({
        rowNumber: row.matchedSheetRowNumber,
        cellA1,
        matchColumnValue: matchVal,
        currentTargetValue: currentTargetVal,
        newTargetValue: newVal,
        fileName: row.fileName,
      });
    }
    return items;
  }, [
    unsyncedCrossCheckRows,
    sheetRows,
    targetColIndex,
    matchColIndex,
    skipExistingTarget,
    targetColumnLetter,
  ]);

  const filteredCrossCheckRows = useMemo(() => {
    return unsyncedCrossCheckRows.filter((row) => {
      if (crossCheckFilter === 'all') return true;
      const isMatched = row.matchedSheetRowNumber !== null;
      const currentTargetVal = isMatched
        ? String(sheetRows[row.matchedSheetRowNumber! - 2]?.[targetColIndex] ?? '').trim()
        : '';
      if (crossCheckFilter === 'unmatched') return !isMatched;
      if (crossCheckFilter === 'filled') return isMatched && currentTargetVal.length > 0;
      if (crossCheckFilter === 'ready') {
        return (
          isMatched &&
          row.newHakmilikId.trim().length > 0 &&
          (!skipExistingTarget || currentTargetVal.length === 0)
        );
      }
      return true;
    });
  }, [unsyncedCrossCheckRows, crossCheckFilter, sheetRows, targetColIndex, skipExistingTarget]);

  const markPdfProcessed = useCallback(
    (file: DrivePdfFile) => {
      const folderId = selectedFolder?.id ?? '';
      setProcessedPdfMap((prev) => ({
        ...prev,
        [file.id]: {
          id: file.id,
          name: file.name,
          folderId,
          extractedAt: new Date().toISOString(),
          reason: 'extracted',
        },
      }));
      setSelectedPdfIds((prev) => {
        if (!prev[file.id]) return prev;
        const next = { ...prev };
        delete next[file.id];
        return next;
      });
    },
    [selectedFolder]
  );

  const handleRemovePdfs = useCallback(
    (targetFiles: DrivePdfFile[]) => {
      if (targetFiles.length === 0) return;
      const nowIso = new Date().toISOString();
      const folderId = selectedFolder?.id ?? '';
      const targetIds = new Set(targetFiles.map((f) => f.id));

      setProcessedPdfMap((prev) => {
        const next = { ...prev };
        for (const pdf of targetFiles) {
          next[pdf.id] = {
            id: pdf.id,
            name: pdf.name,
            folderId,
            extractedAt: nowIso,
            reason: 'removed',
          };
        }
        return next;
      });

      setSelectedPdfIds((prev) => {
        const next = { ...prev };
        for (const id of targetIds) {
          delete next[id];
        }
        return next;
      });

      setBanner({
        type: 'info',
        text:
          targetFiles.length === 1
            ? `Fail "${targetFiles[0].name}" dikeluarkan daripada senarai (fail di Google Drive kekal selamat).`
            : `${targetFiles.length} fail PDF dikeluarkan daripada senarai (fail di Google Drive kekal selamat).`,
      });
    },
    [selectedFolder]
  );

  const handleRestorePdf = useCallback((pdfId: string) => {
    setProcessedPdfMap((prev) => {
      if (!prev[pdfId]) return prev;
      const next = { ...prev };
      delete next[pdfId];
      return next;
    });
    setExtractionStatusMap((prev) => {
      if (!prev[pdfId]) return prev;
      const next = { ...prev };
      delete next[pdfId];
      return next;
    });
  }, []);

  const handleMarkAllPendingProcessed = useCallback(() => {
    if (pendingPdfs.length === 0) return;
    const nowIso = new Date().toISOString();
    const folderId = selectedFolder?.id ?? '';
    setProcessedPdfMap((prev) => {
      const next = { ...prev };
      for (const pdf of pendingPdfs) {
        next[pdf.id] = {
          id: pdf.id,
          name: pdf.name,
          folderId,
          extractedAt: nowIso,
          reason: 'removed',
        };
      }
      return next;
    });
    setSelectedPdfIds({});
    setBanner({
      type: 'info',
      text: `${pendingPdfs.length} fail PDF sedia ada dikeluarkan daripada senarai menunggu supaya hanya fail baharu yang masuk ke folder akan auto-diekstrak.`,
    });
  }, [pendingPdfs, selectedFolder]);

  const handleClearFolderProcessedHistory = useCallback(
    (scope: 'extracted' | 'removed') => {
      const folderId = selectedFolder?.id ?? '';
      const folderPdfIds = new Set(pdfs.map((p) => p.id));
      const removedIdsToKeepDoneReset = new Set<string>();

      setProcessedPdfMap((prev) => {
        const next: Record<string, ProcessedPdfRecord> = {};
        for (const [id, rec] of Object.entries(prev)) {
          const belongsToCurrent =
            folderPdfIds.has(id) || (folderId && rec.folderId === folderId);
          const recReason = rec.reason === 'removed' ? 'removed' : 'extracted';
          if (belongsToCurrent && recReason === scope) {
            removedIdsToKeepDoneReset.add(id);
            continue;
          }
          next[id] = rec;
        }
        return next;
      });

      if (scope === 'extracted') {
        setExtractionStatusMap((prev) => {
          const next: Record<string, ExtractionStatus> = {};
          for (const [id, st] of Object.entries(prev)) {
            if (!folderPdfIds.has(id) || st.state === 'extracting') {
              next[id] = st;
            }
          }
          return next;
        });
      } else if (removedIdsToKeepDoneReset.size > 0) {
        setExtractionStatusMap((prev) => {
          const next = { ...prev };
          for (const id of removedIdsToKeepDoneReset) {
            if (next[id] && next[id].state !== 'extracting') {
              delete next[id];
            }
          }
          return next;
        });
      }
      setPdfFilter('pending');
    },
    [selectedFolder, pdfs]
  );

  const extractFiles = useCallback(
    async (
      targetFiles: DrivePdfFile[],
      options?: { isAuto?: boolean; engineOverride?: ExtractionEngine }
    ) => {
      if (isExtractingRef.current) return;
      const activeToken = getAccessToken() || token;
      if (!activeToken) {
        handleAuthExpired();
        return;
      }
      if (targetFiles.length === 0) return;

      const isAuto = Boolean(options?.isAuto);
      const effectiveEngine = options?.engineOverride ?? extractionEngine;
      isExtractingRef.current = true;
      cancelBatchRef.current = false;
      if (!isAuto) {
        setBanner(null);
      }

      let successCount = 0;
      let errorCount = 0;
      let autoWrittenCount = 0;
      let heldForReviewCount = 0;
      let lastAutoWriteError = '';
      let quotaHit = false;
      let hardDailyQuotaHit = false;
      let lastQuotaMessage = '';
      // Local text extraction uses 0 API quota and runs rapidly; Gemini Free Tier paces >5 files at ~12.5s/file
      let interFileDelayMs =
        effectiveEngine === 'local' ? 150 : isAuto || targetFiles.length > 5 ? 12500 : 1500;

      const currentSheetRows = sheetRowsRef.current;

      // Sample reference values from Column D (prioritizing rows where Column U is empty)
      const prioritizedSampleValues =
        syncMode === 'crosscheck'
          ? [
              ...currentSheetRows
                .filter(
                  (r) =>
                    String(r[matchColIndex] ?? '').trim().length > 0 &&
                    !String(r[targetColIndex] ?? '').trim()
                )
                .map((r) => String(r[matchColIndex] ?? '').trim()),
              ...currentSheetRows
                .filter((r) => String(r[matchColIndex] ?? '').trim().length > 0)
                .map((r) => String(r[matchColIndex] ?? '').trim()),
            ].slice(0, effectiveEngine === 'local' ? 150 : 100)
          : [];

      try {
        for (let i = 0; i < targetFiles.length; i++) {
          if (cancelBatchRef.current) break;
          const file = targetFiles[i];

          for (let attempt = 0; attempt < 3; attempt++) {
            if (cancelBatchRef.current) break;

            setBatchProgress({
              current: i + 1,
              total: targetFiles.length,
              currentFileName: file.name,
            });
            setExtractionStatusMap((prev) => ({
              ...prev,
              [file.id]: { state: 'extracting' },
            }));

            try {
              if (syncMode === 'crosscheck') {
                const result = await extractCrossCheckViaServer(activeToken, {
                  fileId: file.id,
                  fileName: file.name,
                  matchColumnLetter,
                  matchColumnHeader: matchColumnHeaderName,
                  targetColumnLetter,
                  targetColumnHeader: targetColumnHeaderName,
                  sampleMatchValues: Array.from(new Set(prioritizedSampleValues)),
                  customInstructions,
                  engine: effectiveEngine,
                });

                const latestSheetRows = sheetRowsRef.current;
                const matchResults = result.matches.map((m) =>
                  findBestSheetRowMatch(
                    m.matchValue,
                    m.alternativeIdentifiers,
                    file.name,
                    latestSheetRows,
                    matchColIndex,
                    matchColumnLetter
                  )
                );

                const newMatches: CrossCheckRow[] = result.matches.map((m, idx) => {
                  const matched = matchResults[idx];
                  return {
                    rowKey: `cc_${file.id}_${idx}_${Date.now()}`,
                    fileId: file.id,
                    fileName: file.name,
                    documentSummary: result.documentSummary,
                    extractedMatchValue: m.matchValue,
                    alternativeIdentifiers: m.alternativeIdentifiers,
                    newHakmilikId: m.newHakmilikId,
                    evidence: m.evidence,
                    rawTextPreview: result.rawTextPreview,
                    candidateTokens: result.candidateTokens,
                    extractionEngineUsed: effectiveEngine,
                    matchedSheetRowNumber: matched.rowNumber,
                    matchedReason: matched.reason,
                    synced: false,
                  };
                });

                // Safe auto-write into target Column U when opt-in toggle is ON
                let fileAutoWritten = 0;
                const activeSpreadsheet = spreadsheetRef.current;
                const activeTabTitle = selectedTabRef.current;
                if (
                  autoWriteTargetEnabledRef.current &&
                  activeSpreadsheet?.spreadsheetId &&
                  activeTabTitle &&
                  latestSheetRows.length > 0
                ) {
                  const seenCells = new Set<string>();
                  const duplicateCells = new Set<string>();
                  for (const row of newMatches) {
                    if (row.matchedSheetRowNumber === null) continue;
                    const cellA1 = `${targetColumnLetter}${row.matchedSheetRowNumber}`;
                    if (seenCells.has(cellA1)) {
                      duplicateCells.add(cellA1);
                    } else {
                      seenCells.add(cellA1);
                    }
                  }

                  const autoUpdates: Array<{
                    idx: number;
                    rowNumber: number;
                    cellA1: string;
                    value: string;
                  }> = [];

                  for (let idx = 0; idx < newMatches.length; idx++) {
                    const row = newMatches[idx];
                    const matched = matchResults[idx];
                    const newVal = row.newHakmilikId.trim();
                    if (matched.rowNumber === null || !matched.isUnique || !newVal) continue;

                    const cellA1 = `${targetColumnLetter}${matched.rowNumber}`;
                    if (duplicateCells.has(cellA1)) continue;

                    const currentTargetVal = String(
                      latestSheetRows[matched.rowNumber - 2]?.[targetColIndex] ?? ''
                    ).trim();
                    if (currentTargetVal.length > 0) continue;

                    autoUpdates.push({
                      idx,
                      rowNumber: matched.rowNumber,
                      cellA1,
                      value: newVal,
                    });
                  }

                  if (autoUpdates.length > 0) {
                    try {
                      await batchUpdateSheetCells(
                        activeToken,
                        activeSpreadsheet.spreadsheetId,
                        activeTabTitle,
                        autoUpdates.map((u) => ({ cellA1: u.cellA1, value: u.value }))
                      );

                      const updatedSheetRows = latestSheetRows.map((r) => [...r]);
                      for (const u of autoUpdates) {
                        const arrIdx = u.rowNumber - 2;
                        if (arrIdx >= 0 && arrIdx < updatedSheetRows.length) {
                          const rowArr = updatedSheetRows[arrIdx];
                          while (rowArr.length <= targetColIndex) {
                            rowArr.push('');
                          }
                          rowArr[targetColIndex] = u.value;
                        }
                        newMatches[u.idx] = {
                          ...newMatches[u.idx],
                          synced: true,
                          matchedReason: `${newMatches[u.idx].matchedReason} · Auto-tulis ke ${u.cellA1}`,
                        };
                      }
                      sheetRowsRef.current = updatedSheetRows;
                      setSheetRows(updatedSheetRows);
                      fileAutoWritten = autoUpdates.length;
                      autoWrittenCount += autoUpdates.length;
                    } catch (writeErr: unknown) {
                      if (writeErr instanceof GoogleAuthExpiredError) {
                        throw writeErr;
                      }
                      lastAutoWriteError =
                        writeErr instanceof Error
                          ? writeErr.message
                          : 'Gagal menulis automatik ke Google Sheet.';
                    }
                  }
                }

                heldForReviewCount += newMatches.filter((r) => !r.synced).length;

                setCrossCheckRows((prev) => [
                  ...prev.filter((r) => r.fileId !== file.id || r.synced),
                  ...newMatches,
                ]);
                setExtractionStatusMap((prev) => ({
                  ...prev,
                  [file.id]: {
                    state: 'done',
                    summary:
                      fileAutoWritten > 0
                        ? `${result.documentSummary} (Auto-tulis ${fileAutoWritten} rekod ke Lajur ${targetColumnLetter})`
                        : result.documentSummary,
                    rowCount: newMatches.length,
                  },
                }));
                markPdfProcessed(file);
                successCount++;
                break;
              } else {
                const result = await extractPdfViaServer(activeToken, {
                  fileId: file.id,
                  fileName: file.name,
                  columns,
                  customInstructions,
                  engine: effectiveEngine,
                });

                const nowLabel = new Date().toLocaleString('ms-MY', {
                  day: '2-digit',
                  month: '2-digit',
                  year: 'numeric',
                  hour: '2-digit',
                  minute: '2-digit',
                });

                const newRows: ExtractedRow[] = result.rows.map((rawValues, rIdx) => {
                  const filledValues: Record<string, string> = {};
                  for (const col of columns) {
                    if (col.systemKey === 'fileName') {
                      filledValues[col.name] = file.name;
                    } else if (col.systemKey === 'fileId') {
                      filledValues[col.name] = file.id;
                    } else if (col.systemKey === 'updatedAt') {
                      filledValues[col.name] = nowLabel;
                    } else {
                      filledValues[col.name] = rawValues[col.name] ?? '';
                    }
                  }
                  return {
                    rowKey: `${file.id}_${rIdx}_${Date.now()}`,
                    fileId: file.id,
                    fileName: file.name,
                    documentSummary: result.documentSummary,
                    values: filledValues,
                    synced: false,
                  };
                });

                setExtractedRows((prev) => [
                  ...prev.filter((r) => r.fileId !== file.id || r.synced),
                  ...newRows,
                ]);
                setExtractionStatusMap((prev) => ({
                  ...prev,
                  [file.id]: {
                    state: 'done',
                    summary: result.documentSummary,
                    rowCount: newRows.length,
                  },
                }));
                markPdfProcessed(file);
                successCount++;
                break;
              }
            } catch (err: unknown) {
              if (err instanceof GoogleAuthExpiredError) {
                setBatchProgress(null);
                if (isAuto) {
                  setAutoWatchEnabled(false);
                }
                handleAuthExpired();
                return;
              }

              if (err instanceof GeminiRateLimitError && !err.isDailyQuota && attempt < 2) {
                interFileDelayMs = 13000;
                const waitSec = Math.max(5, err.retryAfterSeconds + 2);
                for (let s = waitSec; s > 0; s--) {
                  if (cancelBatchRef.current) break;
                  setBatchProgress({
                    current: i + 1,
                    total: targetFiles.length,
                    currentFileName: file.name,
                    waitingSeconds: s,
                    statusText: `Had kuota percuma (5 fail/minit) dicapai. Mencuba semula "${file.name}" dalam ${s}s...`,
                  });
                  await new Promise((resolve) => setTimeout(resolve, 1000));
                }
                if (cancelBatchRef.current) {
                  setExtractionStatusMap((prev) => {
                    const next = { ...prev };
                    delete next[file.id];
                    return next;
                  });
                  break;
                }
                continue;
              }

              const errMsg = err instanceof Error ? err.message : 'Gagal mengekstrak PDF.';
              errorCount++;
              setExtractionStatusMap((prev) => ({
                ...prev,
                [file.id]: {
                  state: 'error',
                  message: errMsg,
                },
              }));

              if (err instanceof GeminiRateLimitError || isQuotaOrRateLimitError(errMsg)) {
                quotaHit = true;
                lastQuotaMessage = errMsg;
                if (err instanceof GeminiRateLimitError && err.isDailyQuota) {
                  hardDailyQuotaHit = true;
                }
                if (isAuto) {
                  setAutoWatchEnabled(false);
                  setAutoWatchPausedReason(errMsg);
                }
              }
              break;
            }
          }

          if (cancelBatchRef.current || hardDailyQuotaHit || (quotaHit && isAuto)) {
            break;
          }

          // Space out requests cleanly in 500ms increments so Henti responds immediately
          if (i < targetFiles.length - 1) {
            const steps = Math.ceil(interFileDelayMs / 500);
            for (let step = 0; step < steps; step++) {
              if (cancelBatchRef.current) break;
              if (interFileDelayMs >= 10000) {
                const secLeft = Math.ceil(((steps - step) * 500) / 1000);
                setBatchProgress({
                  current: i + 1,
                  total: targetFiles.length,
                  currentFileName: file.name,
                  waitingSeconds: secLeft,
                  statusText: `Selesai "${file.name}". Menunggu ${secLeft}s sebelum fail seterusnya (had 5 fail/minit Free Tier)...`,
                });
              }
              await new Promise((resolve) => setTimeout(resolve, 500));
            }
          }
        }
      } finally {
        isExtractingRef.current = false;
        setBatchProgress(null);
        if (!isAuto) {
          setSelectedPdfIds({});
        }
      }

      if (cancelBatchRef.current) {
        setBanner({
          type: 'info',
          text:
            successCount > 0
              ? `Pemprosesan dihentikan oleh pengguna. ${successCount} fail berjaya diekstrak; selebihnya kekal di senarai menunggu.`
              : 'Pemprosesan dihentikan oleh pengguna.',
        });
        return;
      }

      if (quotaHit) {
        setBanner({
          type: 'error',
          text:
            lastQuotaMessage ||
            (successCount > 0
              ? `${successCount} fail berjaya diproses sebelum had kuota Gemini API dicapai.`
              : 'Had kuota Gemini API dicapai (429).'),
        });
        return;
      }

      if (successCount > 0 && errorCount === 0) {
        if (syncMode === 'crosscheck' && autoWrittenCount > 0) {
          setBanner({
            type: lastAutoWriteError ? 'info' : 'success',
            text:
              heldForReviewCount === 0 && !lastAutoWriteError
                ? `Auto-tulis selesai: ${autoWrittenCount} rekod daripada ${successCount} fail PDF terus diisi ke Lajur ${targetColumnLetter} Google Sheet.`
                : `${autoWrittenCount} rekod ditulis automatik ke Lajur ${targetColumnLetter}; ${heldForReviewCount} rekod ditahan di tab 03. Padanan & Sheet untuk semakan manual.${lastAutoWriteError ? ` (Ralat tulis: ${lastAutoWriteError})` : ''}`,
          });
          if (!isAuto) {
            setActiveSection('preview');
            setPreviewMode(heldForReviewCount === 0 && !lastAutoWriteError ? 'existing' : 'new');
          }
        } else {
          setBanner({
            type: lastAutoWriteError ? 'info' : 'success',
            text: lastAutoWriteError
              ? `${successCount} fail diekstrak tetapi gagal auto-tulis ke Sheet (${lastAutoWriteError}). Sila sahkan di tab 03. Padanan & Sheet.`
              : isAuto
              ? `Auto-ekstrak: ${successCount} fail PDF baharu selesai diproses dan dikeluarkan daripada senarai menunggu. Semak hasil di tab 03. Padanan & Sheet.`
              : syncMode === 'crosscheck'
              ? `${successCount} dokumen PDF selesai disemak silang dengan Lajur ${matchColumnLetter} dan dikeluarkan daripada senarai menunggu. Semak padanan sebelum melengkapkan Lajur ${targetColumnLetter}.`
              : `${successCount} dokumen PDF berjaya diekstrak dan dikeluarkan daripada senarai menunggu. Semak data di jadual pratonton sebelum mengemas kini Google Sheet.`,
          });
          if (!isAuto) {
            setActiveSection('preview');
            setPreviewMode('new');
          }
        }
      } else if (successCount > 0) {
        setBanner({
          type: 'info',
          text:
            autoWrittenCount > 0
              ? `${successCount} fail berjaya (${autoWrittenCount} ditulis automatik ke Lajur ${targetColumnLetter}), ${errorCount} gagal.`
              : `${successCount} dokumen berjaya diekstrak, ${errorCount} gagal. Sila semak butiran ralat pada senarai PDF.`,
        });
      } else if (errorCount > 0) {
        setBanner({
          type: 'error',
          text: `Pengekstrakan gagal bagi ${errorCount} dokumen. Sila semak mesej ralat pada baris fail.`,
        });
      }
    },
    [
      token,
      handleAuthExpired,
      syncMode,
      extractionEngine,
      matchColIndex,
      targetColIndex,
      matchColumnLetter,
      matchColumnHeaderName,
      targetColumnLetter,
      targetColumnHeaderName,
      customInstructions,
      columns,
      markPdfProcessed,
    ]
  );

  const checkFolderForNewPdfs = useCallback(
    async (triggerSource: 'auto' | 'manual') => {
      const activeToken = getAccessToken() || token;
      const folderId = selectedFolder?.id;
      if (!activeToken || !folderId || needsAuth) return;
      if (isPollingRef.current || isExtractingRef.current) return;

      isPollingRef.current = true;
      if (triggerSource === 'manual') {
        setIsPollingFolder(true);
      }

      try {
        const files = await listFolderPdfs(activeToken, folderId);
        setPdfs(files);
        setSelectedPdfIds((prev) => {
          const validIds = new Set(files.map((f) => f.id));
          const next: Record<string, boolean> = {};
          for (const [id, val] of Object.entries(prev)) {
            if (val && validIds.has(id)) next[id] = true;
          }
          return next;
        });
        setLastFolderCheckAt(
          new Date().toLocaleTimeString('ms-MY', {
            hour: '2-digit',
            minute: '2-digit',
            second: '2-digit',
          })
        );

        if (triggerSource === 'auto' || autoWatchEnabled) {
          const newPendingFiles = files.filter((file) => {
            if (processedPdfMapRef.current[file.id]) return false;
            const st = extractionStatusMapRef.current[file.id]?.state;
            if (st === 'done' || st === 'extracting' || st === 'error') return false;
            if (isPdfAlreadyCompleted(file)) return false;
            return true;
          });

          if (newPendingFiles.length > 0) {
            await extractFiles(newPendingFiles, { isAuto: true });
          }
        }
      } catch (err: unknown) {
        if (err instanceof GoogleAuthExpiredError) {
          setAutoWatchEnabled(false);
          handleAuthExpired();
          return;
        }
        if (triggerSource === 'manual') {
          setBanner({
            type: 'error',
            text: err instanceof Error ? err.message : 'Gagal menyemak folder Google Drive.',
          });
        }
      } finally {
        isPollingRef.current = false;
        if (triggerSource === 'manual') {
          setIsPollingFolder(false);
        }
      }
    },
    [
      token,
      selectedFolder,
      needsAuth,
      autoWatchEnabled,
      isPdfAlreadyCompleted,
      extractFiles,
      handleAuthExpired,
    ]
  );

  // Background polling timer when Auto-Pantau is active
  useEffect(() => {
    if (!autoWatchEnabled || !token || !selectedFolder?.id || needsAuth) return;

    void checkFolderForNewPdfs('auto');
    const timerId = window.setInterval(() => {
      void checkFolderForNewPdfs('auto');
    }, pollIntervalSec * 1000);

    return () => {
      window.clearInterval(timerId);
    };
  }, [autoWatchEnabled, token, selectedFolder?.id, needsAuth, pollIntervalSec, checkFolderForNewPdfs]);

  const handleSelectAllPending = () => {
    const next: Record<string, boolean> = {};
    for (const pdf of filteredPdfs) {
      if (!isPdfAlreadyCompleted(pdf) && !isPdfExtracted(pdf) && !isPdfRemoved(pdf)) {
        next[pdf.id] = true;
      }
    }
    setSelectedPdfIds(next);
  };

  // Cross-Check table handlers
  const handleUpdateCrossCheckRow = (rowKey: string, patch: Partial<CrossCheckRow>) => {
    setCrossCheckRows((prev) =>
      prev.map((row) => (row.rowKey === rowKey ? { ...row, ...patch } : row))
    );
  };

  const handleRematchRow = (row: CrossCheckRow) => {
    const matched = findBestSheetRowMatch(
      row.extractedMatchValue,
      row.alternativeIdentifiers,
      row.fileName,
      sheetRows,
      matchColIndex,
      matchColumnLetter
    );
    handleUpdateCrossCheckRow(row.rowKey, {
      matchedSheetRowNumber: matched.rowNumber,
      matchedReason: matched.reason,
    });
  };

  const handleRematchAll = () => {
    setCrossCheckRows((prev) =>
      prev.map((row) => {
        if (row.synced) return row;
        const matched = findBestSheetRowMatch(
          row.extractedMatchValue,
          row.alternativeIdentifiers,
          row.fileName,
          sheetRows,
          matchColIndex,
          matchColumnLetter
        );
        return {
          ...row,
          matchedSheetRowNumber: matched.rowNumber,
          matchedReason: matched.reason,
        };
      })
    );
  };

  const handleSwapOldNewRow = (row: CrossCheckRow) => {
    const nextOld = row.newHakmilikId.trim();
    const nextNew = row.extractedMatchValue.trim();
    const matched = findBestSheetRowMatch(
      nextOld,
      [],
      row.fileName,
      sheetRows,
      matchColIndex,
      matchColumnLetter
    );
    handleUpdateCrossCheckRow(row.rowKey, {
      extractedMatchValue: nextOld,
      newHakmilikId: nextNew,
      alternativeIdentifiers: [],
      matchedSheetRowNumber: matched.rowNumber,
      matchedReason: matched.reason,
    });
  };

  const handleSwapOldNewAll = () => {
    setCrossCheckRows((prev) =>
      prev.map((row) => {
        if (row.synced) return row;
        const nextOld = row.newHakmilikId.trim();
        const nextNew = row.extractedMatchValue.trim();
        const matched = findBestSheetRowMatch(
          nextOld,
          [],
          row.fileName,
          sheetRows,
          matchColIndex,
          matchColumnLetter
        );
        return {
          ...row,
          extractedMatchValue: nextOld,
          newHakmilikId: nextNew,
          alternativeIdentifiers: [],
          matchedSheetRowNumber: matched.rowNumber,
          matchedReason: matched.reason,
        };
      })
    );
  };

  const handleDeleteCrossCheckRow = (rowKey: string) => {
    setCrossCheckRows((prev) => prev.filter((r) => r.rowKey !== rowKey));
  };

  // Append table handlers
  const handleCellChange = (rowKey: string, columnName: string, nextValue: string) => {
    setExtractedRows((prev) =>
      prev.map((row) =>
        row.rowKey === rowKey
          ? {
              ...row,
              values: { ...row.values, [columnName]: nextValue },
            }
          : row
      )
    );
  };

  const handleDeletePreviewRow = (rowKey: string) => {
    setExtractedRows((prev) => prev.filter((r) => r.rowKey !== rowKey));
  };

  const handleAddManualRow = () => {
    const values: Record<string, string> = {};
    for (const col of columns) {
      values[col.name] = '';
    }
    setExtractedRows((prev) => [
      ...prev,
      {
        rowKey: `manual_${Date.now()}`,
        fileId: 'manual',
        fileName: 'Entri Manual',
        documentSummary: 'Baris ditambah secara manual',
        values,
        synced: false,
      },
    ]);
  };

  const handleConfirmWriteToSheet = async () => {
    const activeToken = getAccessToken() || token;
    if (!activeToken || !spreadsheet || !selectedTab) return;

    setIsWritingSheet(true);
    try {
      if (syncMode === 'crosscheck') {
        if (readyCrossCheckUpdates.length === 0) return;

        const { totalUpdatedCells } = await batchUpdateSheetCells(
          activeToken,
          spreadsheet.spreadsheetId,
          selectedTab,
          readyCrossCheckUpdates.map((u) => ({
            cellA1: u.cellA1,
            value: u.newTargetValue,
          }))
        );

        const updatedRowNums = new Set(readyCrossCheckUpdates.map((u) => u.rowNumber));
        setCrossCheckRows((prev) =>
          prev.map((r) =>
            r.matchedSheetRowNumber !== null && updatedRowNums.has(r.matchedSheetRowNumber)
              ? { ...r, synced: true }
              : r
          )
        );

        setIsConfirmWriteOpen(false);
        await refreshSheetTabData(spreadsheet.spreadsheetId, selectedTab, activeToken, false);
        setPreviewMode('existing');
        setBanner({
          type: 'success',
          text: `Berjaya melengkapkan ${totalUpdatedCells} sel di Lajur ${targetColumnLetter} dalam "${spreadsheet.title}" (tab: ${selectedTab}).`,
        });
      } else {
        if (unsyncedAppendRows.length === 0) return;
        const targetHeaders =
          sheetHeaders.length > 0 ? sheetHeaders : columns.map((c) => c.name);

        if (sheetHeaders.length === 0) {
          await writeSheetHeaders(
            activeToken,
            spreadsheet.spreadsheetId,
            selectedTab,
            targetHeaders
          );
        }

        const matrix = unsyncedAppendRows.map((row) =>
          targetHeaders.map((header) => row.values[header] ?? '')
        );

        const { updatedRows } = await appendSheetRows(
          activeToken,
          spreadsheet.spreadsheetId,
          selectedTab,
          matrix
        );

        const syncedKeys = new Set(unsyncedAppendRows.map((r) => r.rowKey));
        setExtractedRows((prev) =>
          prev.map((r) => (syncedKeys.has(r.rowKey) ? { ...r, synced: true } : r))
        );

        setIsConfirmWriteOpen(false);
        await refreshSheetTabData(spreadsheet.spreadsheetId, selectedTab, activeToken, false);
        setPreviewMode('existing');
        setBanner({
          type: 'success',
          text: `Berjaya menambah ${updatedRows} baris baharu ke dalam "${spreadsheet.title}" (tab: ${selectedTab}).`,
        });
      }
    } catch (err: unknown) {
      if (err instanceof GoogleAuthExpiredError) {
        setIsConfirmWriteOpen(false);
        handleAuthExpired();
        return;
      }
      setBanner({
        type: 'error',
        text: err instanceof Error ? err.message : 'Gagal mengemaskini Google Sheet.',
      });
      setIsConfirmWriteOpen(false);
    } finally {
      setIsWritingSheet(false);
    }
  };

  const handleExportCsv = () => {
    const escapeCsv = (val: string) => {
      const s = String(val ?? '');
      if (s.includes('"') || s.includes(',') || s.includes('\n')) {
        return `"${s.replace(/"/g, '""')}"`;
      }
      return s;
    };

    if (syncMode === 'crosscheck') {
      if (unsyncedCrossCheckRows.length === 0) return;
      const headers = [
        'Fail PDF',
        `ID Hakmilik Lama PDF (Padanan Lajur ${matchColumnLetter})`,
        'Baris Google Sheet',
        `ID Hakmilik di Lajur ${matchColumnLetter} (Sheet)`,
        `Nilai Semasa Lajur ${targetColumnLetter}`,
        `ID Hakmilik Baru (Lajur ${targetColumnLetter})`,
        'Bukti / Petikan PDF',
      ];
      const csvLines = [
        headers.map(escapeCsv).join(','),
        ...unsyncedCrossCheckRows.map((r) => {
          const sRow =
            r.matchedSheetRowNumber !== null
              ? sheetRows[r.matchedSheetRowNumber - 2] ?? []
              : [];
          return [
            r.fileName,
            r.extractedMatchValue,
            r.matchedSheetRowNumber ? String(r.matchedSheetRowNumber) : '',
            String(sRow[matchColIndex] ?? ''),
            String(sRow[targetColIndex] ?? ''),
            r.newHakmilikId,
            r.evidence,
          ]
            .map(escapeCsv)
            .join(',');
        }),
      ];
      const blob = new Blob([csvLines.join('\n')], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `padanan_lajur_${matchColumnLetter}_ke_${targetColumnLetter}_${new Date().toISOString().slice(0, 10)}.csv`;
      link.click();
      URL.revokeObjectURL(url);
      return;
    }

    if (unsyncedAppendRows.length === 0) return;
    const headers = columns.map((c) => c.name);
    const csvLines = [
      headers.map(escapeCsv).join(','),
      ...unsyncedAppendRows.map((row) =>
        headers.map((h) => escapeCsv(row.values[h] ?? '')).join(',')
      ),
    ];
    const blob = new Blob([csvLines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `pratonton_data_pdf_${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  };

  const displayHeaders = sheetHeaders.length > 0 ? sheetHeaders : columns.map((c) => c.name);
  const previewCount =
    syncMode === 'crosscheck' ? unsyncedCrossCheckRows.length : unsyncedAppendRows.length;

  const SHEET_PAGE_SIZE = 200;

  const displayedSheetRows = useMemo(() => {
    const q = sheetSearch.trim().toLowerCase();
    return sheetRows
      .map((row, idx) => ({ row, rowNumber: idx + 2 }))
      .filter((item) => {
        if (sheetEmptyTargetOnly) {
          const hasMatch = String(item.row[matchColIndex] ?? '').trim().length > 0;
          const hasTarget = String(item.row[targetColIndex] ?? '').trim().length > 0;
          if (!hasMatch || hasTarget) return false;
        }
        if (q) {
          const hit = item.row.some((cell) => String(cell ?? '').toLowerCase().includes(q));
          if (!hit && !String(item.rowNumber).includes(q)) return false;
        }
        return true;
      });
  }, [sheetRows, sheetEmptyTargetOnly, sheetSearch, matchColIndex, targetColIndex]);

  const totalSheetPages = Math.max(1, Math.ceil(displayedSheetRows.length / SHEET_PAGE_SIZE));
  const safeSheetPage = Math.min(sheetPage, totalSheetPages);
  const paginatedSheetRows = useMemo(() => {
    const start = (safeSheetPage - 1) * SHEET_PAGE_SIZE;
    return displayedSheetRows.slice(start, start + SHEET_PAGE_SIZE);
  }, [displayedSheetRows, safeSheetPage]);

  useEffect(() => {
    setSheetPage(1);
  }, [sheetSearch, sheetEmptyTargetOnly, selectedTab]);

  return (
    <div id="top" className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Top Bar Contract: [Brand title, one line] — [4 nav links] — [1 primary action] */}
      <header className="sticky top-0 z-30 border-b border-slate-200 bg-white">
        <div className="mx-auto flex h-16 max-w-[1440px] items-center justify-between gap-8 px-4 sm:px-6 lg:px-8">
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              setActiveSection('setup');
            }}
            className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            Kemaskini Hakmilik KPPU
          </a>

          {!needsAuth && (
            <nav className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600">
              <button
                type="button"
                onClick={() => setActiveSection('setup')}
                className={`whitespace-nowrap shrink-0 py-1 transition-colors ${
                  activeSection === 'setup'
                    ? 'text-emerald-800 underline decoration-emerald-700 decoration-2 underline-offset-8'
                    : 'hover:text-slate-900'
                }`}
              >
                Sumber & Sasaran
              </button>
              <button
                type="button"
                onClick={() => setActiveSection('pdfs')}
                className={`whitespace-nowrap shrink-0 py-1 transition-colors ${
                  activeSection === 'pdfs'
                    ? 'text-emerald-800 underline decoration-emerald-700 decoration-2 underline-offset-8'
                    : 'hover:text-slate-900'
                }`}
              >
                Senarai PDF
              </button>
              <button
                type="button"
                onClick={() => setActiveSection('preview')}
                className={`whitespace-nowrap shrink-0 py-1 transition-colors ${
                  activeSection === 'preview'
                    ? 'text-emerald-800 underline decoration-emerald-700 decoration-2 underline-offset-8'
                    : 'hover:text-slate-900'
                }`}
              >
                Padanan & Sheet
              </button>
              <button
                type="button"
                onClick={() => setActiveSection('columns')}
                className={`whitespace-nowrap shrink-0 py-1 transition-colors ${
                  activeSection === 'columns'
                    ? 'text-emerald-800 underline decoration-emerald-700 decoration-2 underline-offset-8'
                    : 'hover:text-slate-900'
                }`}
              >
                Tetapan Lajur
              </button>
            </nav>
          )}

          <div className="flex items-center shrink-0">
            {needsAuth ? (
              <GoogleSignInButton
                onClick={handleLogin}
                disabled={isLoggingIn || authChecking}
                label={isLoggingIn ? 'Menyambung...' : 'Sign in with Google'}
              />
            ) : (
              <button
                type="button"
                onClick={handleLogout}
                className="inline-flex h-9 items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                <LogOut className="h-3.5 w-3.5 text-slate-500" />
                <span>Log Keluar</span>
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Main Content */}
      {authChecking ? (
        <main className="flex flex-1 items-center justify-center p-6">
          <div className="flex items-center gap-2.5 text-sm text-slate-600">
            <Loader2 className="h-4 w-4 animate-spin text-emerald-700" />
            <span>Menyemak sesi akaun Google...</span>
          </div>
        </main>
      ) : needsAuth ? (
        <main className="mx-auto flex w-full max-w-4xl flex-1 flex-col justify-center px-4 py-12 sm:px-6">
          <div className="rounded-2xl border border-slate-200 bg-white p-8 sm:p-10">
            <p className="text-xs font-medium text-emerald-800">
              Semakan Silang Lajur D ke Lajur U · Google Drive & Sheets
            </p>
            <h1 className="mt-2 max-w-2xl text-2xl font-bold tracking-tight text-slate-900 sm:text-3xl [text-wrap:balance]">
              Jika ID Hakmilik Lama di PDF sama dengan Lajur D, lengkapkan ID Hakmilik Baru di Lajur U
            </h1>
            <p className="mt-3 max-w-2xl text-sm leading-relaxed text-slate-600">
              Log masuk dengan akaun Google untuk membaca folder PDF anda, memadankan ID Hakmilik
              Lama daripada PDF dengan ID Hakmilik di Lajur D Google Sheet, mengekstrak ID Hakmilik
              Baru, dan mengisi Lajur U secara tepat setelah pengesahan.
            </p>

            {authError && (
              <div className="mt-5 flex items-start gap-2.5 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-700">
                <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
                <span>{authError}</span>
              </div>
            )}

            <div className="mt-6 flex flex-wrap items-center gap-4">
              <GoogleSignInButton
                onClick={handleLogin}
                disabled={isLoggingIn}
                label={isLoggingIn ? 'Menyambung akaun...' : 'Sign in with Google'}
              />
              <span className="text-xs text-slate-500">
                Kebenaran bacaan Google Drive dan kemas kini Google Sheets diperlukan.
              </span>
            </div>

            <div className="mt-10 grid grid-cols-1 gap-6 border-t border-slate-100 pt-8 sm:grid-cols-3">
              <div>
                <div className="text-xs font-semibold text-slate-900">
                  01. Pilih Folder & Sheet
                </div>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Pilih folder PDF dalam Google Drive serta hamparan Google Sheet yang mempunyai
                  data rujukan di Lajur D.
                </p>
              </div>
              <div>
                <div className="text-xs font-semibold text-slate-900">
                  02. Semak Silang PDF & Lajur D
                </div>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Aplikasi membaca ID Hakmilik Baru daripada setiap PDF dan memadankannya dengan
                  baris yang betul di Lajur D.
                </p>
              </div>
              <div>
                <div className="text-xs font-semibold text-slate-900">
                  03. Lengkapkan Lajur U
                </div>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Semak senarai sel sasaran (U2, U3, ...) dan sahkan kemas kini tanpa mengganggu
                  lajur lain dalam Sheet.
                </p>
              </div>
            </div>
          </div>
        </main>
      ) : (
        <main className="mx-auto w-full max-w-[1440px] flex-1 px-4 py-6 sm:px-6 lg:px-8">
          {/* Context & KPI Summary Row */}
          <section className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
            <div className="rounded-xl border border-slate-200 bg-white px-5 py-4">
              <div className="text-xs text-slate-500">Akaun Google</div>
              <div className="mt-1 truncate text-sm font-semibold text-slate-900">
                {user?.displayName || user?.email || 'Pengguna Google'}
              </div>
              <div className="mt-0.5 truncate text-xs text-slate-500">{user?.email}</div>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white px-5 py-4">
              <div className="text-xs text-slate-500">Folder Sumber Drive</div>
              <div className="mt-1 truncate text-sm font-semibold text-slate-900">
                {selectedFolder ? selectedFolder.name : 'Belum dipilih'}
              </div>
              <div className="mt-0.5 text-xs text-slate-500 tabular-nums">
                {selectedFolder
                  ? `${pendingPdfs.length} menunggu · ${extractedPdfsCount} diekstrak${
                      autoWatchEnabled ? ' · Auto-pantau aktif' : ''
                    }`
                  : 'Pilih folder PDF'}
              </div>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white px-5 py-4">
              <div className="text-xs text-slate-500">Google Sheet Sasaran</div>
              <div className="mt-1 truncate text-sm font-semibold text-slate-900">
                {spreadsheet ? spreadsheet.title : 'Belum dipilih'}
              </div>
              <div className="mt-0.5 truncate text-xs text-slate-500 tabular-nums">
                {spreadsheet && selectedTab
                  ? `Tab: ${selectedTab} · ${sheetRows.length} baris (${emptyTargetRowCount} Lajur ${targetColumnLetter} kosong)`
                  : 'Pilih Google Sheet'}
              </div>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white px-5 py-4">
              <div className="text-xs text-slate-500">
                {syncMode === 'crosscheck'
                  ? `Padanan Lajur ${matchColumnLetter} → ${targetColumnLetter}`
                  : 'Pratonton Baris Baharu'}
              </div>
              <div className="mt-1 font-mono text-sm font-semibold text-emerald-700 tabular-nums">
                {syncMode === 'crosscheck'
                  ? `${readyCrossCheckUpdates.length} sel sedia diisi`
                  : `${unsyncedAppendRows.length} baris baharu`}
              </div>
              <div className="mt-0.5 truncate text-xs text-slate-500">
                {syncMode === 'crosscheck'
                  ? `Sasaran: ${targetColumnHeaderName}`
                  : `${columns.length} lajur dikonfigurasi`}
              </div>
            </div>
          </section>

          {/* Status Banner */}
          {banner && (
            <div
              className={`mt-5 flex items-start justify-between gap-4 rounded-xl border px-4 py-3 text-sm ${
                banner.type === 'success'
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                  : banner.type === 'error'
                  ? 'border-red-200 bg-red-50 text-red-800'
                  : 'border-slate-200 bg-white text-slate-800'
              }`}
            >
              <div className="flex items-start gap-2.5">
                {banner.type === 'success' ? (
                  <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-700" />
                ) : (
                  <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
                )}
                <span>{banner.text}</span>
              </div>
              <button
                type="button"
                onClick={() => setBanner(null)}
                className="shrink-0 text-xs font-medium underline underline-offset-2 hover:opacity-80"
              >
                Tutup
              </button>
            </div>
          )}

          {/* Mobile / Tablet Section Switcher */}
          <div className="mt-5 flex overflow-x-auto rounded-lg bg-slate-200/70 p-1 md:hidden">
            {(
              [
                ['setup', '01. Sumber'],
                ['pdfs', `02. PDF (${pendingPdfs.length})`],
                ['preview', `03. Padanan (${previewCount})`],
                ['columns', '04. Lajur'],
              ] as const
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                onClick={() => setActiveSection(key)}
                className={`flex-1 rounded-md px-3 py-2 text-xs font-medium whitespace-nowrap transition-colors ${
                  activeSection === key
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          {/* Main Workspace Grid: Sidebar + Active Viewport */}
          <div className="mt-6 flex flex-col gap-6 lg:flex-row lg:items-start">
            <aside className="hidden lg:flex lg:w-64 lg:shrink-0 lg:flex-col gap-2">
              <div className="rounded-xl border border-slate-200 bg-white p-2">
                <button
                  type="button"
                  onClick={() => setActiveSection('setup')}
                  className={`flex w-full items-center justify-between rounded-lg px-3 py-2.5 text-left text-sm font-medium transition-colors ${
                    activeSection === 'setup'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <span className="inline-flex items-center gap-2.5">
                    <FolderOpen className="h-4 w-4 shrink-0" />
                    <span>01. Sumber & Sasaran</span>
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => setActiveSection('pdfs')}
                  className={`mt-1 flex w-full items-center justify-between rounded-lg px-3 py-2.5 text-left text-sm font-medium transition-colors ${
                    activeSection === 'pdfs'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <span className="inline-flex items-center gap-2.5">
                    <FileText className="h-4 w-4 shrink-0" />
                    <span>02. Senarai PDF</span>
                  </span>
                  <span className="font-mono text-xs opacity-80 tabular-nums">
                    {pendingPdfs.length}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => setActiveSection('preview')}
                  className={`mt-1 flex w-full items-center justify-between rounded-lg px-3 py-2.5 text-left text-sm font-medium transition-colors ${
                    activeSection === 'preview'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <span className="inline-flex items-center gap-2.5">
                    <Table2 className="h-4 w-4 shrink-0" />
                    <span>03. Padanan & Sheet</span>
                  </span>
                  <span className="font-mono text-xs opacity-80 tabular-nums">{previewCount}</span>
                </button>

                <button
                  type="button"
                  onClick={() => setActiveSection('columns')}
                  className={`mt-1 flex w-full items-center justify-between rounded-lg px-3 py-2.5 text-left text-sm font-medium transition-colors ${
                    activeSection === 'columns'
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <span className="inline-flex items-center gap-2.5">
                    <SlidersHorizontal className="h-4 w-4 shrink-0" />
                    <span>04. Tetapan Lajur</span>
                  </span>
                  <span className="font-mono text-xs opacity-80 tabular-nums">
                    {syncMode === 'crosscheck'
                      ? `${matchColumnLetter}→${targetColumnLetter}`
                      : columns.length}
                  </span>
                </button>
              </div>

              {spreadsheet?.spreadsheetUrl && (
                <a
                  href={spreadsheet.spreadsheetUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center justify-between rounded-xl border border-slate-200 bg-white px-4 py-3 text-xs font-medium text-slate-700 hover:bg-slate-50"
                >
                  <span>Buka Google Sheet</span>
                  <ExternalLink className="h-3.5 w-3.5 text-slate-400" />
                </a>
              )}
            </aside>

            <div className="min-w-0 flex-1 space-y-6">
              {/* SECTION 1: SETUP */}
              {activeSection === 'setup' && (
                <div className="space-y-6">
                  {/* Cross-Check Rule Card (D -> U) */}
                  <div className="rounded-xl border border-slate-200 bg-white p-6">
                    <div className="flex flex-col gap-4 border-b border-slate-100 pb-4 sm:flex-row sm:items-center sm:justify-between">
                      <div>
                        <h2 className="text-base font-semibold text-slate-900">
                          Mod Kemas Kini Google Sheet
                        </h2>
                        <p className="mt-0.5 text-xs text-slate-500">
                          Jika ID Hakmilik Lama di PDF sama dengan ID Hakmilik di Lajur{' '}
                          {matchColumnLetter}, isi ID Hakmilik Baru di Lajur {targetColumnLetter}.
                        </p>
                      </div>

                      <div className="flex flex-wrap items-center gap-2 shrink-0">
                        <div className="inline-flex rounded-lg bg-slate-100 p-1">
                          <button
                            type="button"
                            onClick={() => setExtractionEngine('local')}
                            className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors ${
                              extractionEngine === 'local'
                                ? 'bg-white text-emerald-800 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Teks PDF (0 Kuota API)
                          </button>
                          <button
                            type="button"
                            onClick={() => setExtractionEngine('gemini')}
                            className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors ${
                              extractionEngine === 'gemini'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            AI Gemini (Imbasan)
                          </button>
                        </div>

                        <div className="inline-flex rounded-lg bg-slate-100 p-1">
                          <button
                            type="button"
                            onClick={() => setSyncMode('crosscheck')}
                            className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors ${
                              syncMode === 'crosscheck'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Padanan Lajur ({matchColumnLetter} → {targetColumnLetter})
                          </button>
                          <button
                            type="button"
                            onClick={() => setSyncMode('append')}
                            className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors ${
                              syncMode === 'append'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Tambah Baris Baharu
                          </button>
                        </div>
                      </div>
                    </div>

                    {syncMode === 'crosscheck' ? (
                      <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 lg:grid-cols-4">
                        <div className="rounded-lg border border-slate-200 bg-slate-50 p-4">
                          <label className="block text-xs font-medium text-slate-600">
                            Lajur ID Hakmilik di Sheet (Padanan ID Lama PDF)
                          </label>
                          <div className="mt-2 flex items-center gap-2">
                            <input
                              type="text"
                              value={matchColumnLetter}
                              onChange={(e) =>
                                setMatchColumnLetter(sanitizeColumnLetter(e.target.value, 'D'))
                              }
                              maxLength={3}
                              className="h-9 w-16 rounded-md border border-slate-200 bg-white px-2 text-center font-mono text-sm font-semibold uppercase text-slate-900 focus:border-emerald-700 focus:outline-none"
                            />
                            <span className="truncate text-xs text-slate-700">
                              {sheetHeaders[matchColIndex]
                                ? `(${sheetHeaders[matchColIndex]})`
                                : '(ID Hakmilik Lama)'}
                            </span>
                          </div>
                        </div>

                        <div className="rounded-lg border border-slate-200 bg-slate-50 p-4">
                          <label className="block text-xs font-medium text-slate-600">
                            Lajur Sasaran Kemaskini (ID Hakmilik Baru)
                          </label>
                          <div className="mt-2 flex items-center gap-2">
                            <input
                              type="text"
                              value={targetColumnLetter}
                              onChange={(e) =>
                                setTargetColumnLetter(sanitizeColumnLetter(e.target.value, 'U'))
                              }
                              maxLength={3}
                              className="h-9 w-16 rounded-md border border-slate-200 bg-white px-2 text-center font-mono text-sm font-semibold uppercase text-emerald-800 focus:border-emerald-700 focus:outline-none"
                            />
                            <span className="truncate text-xs text-slate-700">
                              {sheetHeaders[targetColIndex]
                                ? `(${sheetHeaders[targetColIndex]})`
                                : '(ID Hakmilik Baru)'}
                            </span>
                          </div>
                        </div>

                        <div className="flex flex-col justify-center rounded-lg border border-slate-200 bg-slate-50 p-4">
                          <label className="flex cursor-pointer items-start gap-2.5 text-xs text-slate-700">
                            <input
                              type="checkbox"
                              checked={skipExistingTarget}
                              onChange={(e) => setSkipExistingTarget(e.target.checked)}
                              className="mt-0.5 h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-700"
                            />
                            <span>
                              <span className="font-medium text-slate-900">
                                Lindungi sel sedia terisi
                              </span>
                              <span className="mt-0.5 block text-slate-500">
                                Langkau baris jika Lajur {targetColumnLetter} sudah mempunyai nilai.
                              </span>
                            </span>
                          </label>
                        </div>

                        <div
                          className={`flex flex-col justify-center rounded-lg border p-4 transition-colors ${
                            autoWriteTargetEnabled
                              ? 'border-emerald-700 bg-emerald-50/70'
                              : 'border-slate-200 bg-slate-50'
                          }`}
                        >
                          <label className="flex cursor-pointer items-start gap-2.5 text-xs text-slate-700">
                            <input
                              type="checkbox"
                              checked={autoWriteTargetEnabled}
                              onChange={(e) => setAutoWriteTargetEnabled(e.target.checked)}
                              className="mt-0.5 h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-700"
                            />
                            <span>
                              <span className="font-medium text-slate-900">
                                Auto-tulis Lajur {targetColumnLetter}
                              </span>
                              <span className="mt-0.5 block text-slate-500">
                                Tulis terus selepas ekstrak jika padanan Lajur {matchColumnLetter}{' '}
                                unik &amp; sel Lajur {targetColumnLetter} kosong.
                              </span>
                            </span>
                          </label>
                        </div>
                      </div>
                    ) : (
                      <p className="mt-4 text-xs text-slate-600">
                        Mod tambah baris baharu akan mengekstrak kesemua {columns.length} lajur yang
                        ditetapkan di &ldquo;Tetapan Lajur&rdquo; dan menambah baris baharu di
                        bahagian bawah Google Sheet.
                      </p>
                    )}
                  </div>

                  <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
                    {/* Drive Folder Panel */}
                    <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-6">
                      <div>
                        <div className="flex items-start justify-between gap-3">
                          <div>
                            <h2 className="text-base font-semibold text-slate-900">
                              Folder Sumber Google Drive
                            </h2>
                            <p className="mt-1 text-xs text-slate-500">
                              Pilih folder yang menyimpan dokumen PDF hakmilik untuk disemak silang.
                            </p>
                          </div>
                          <FolderOpen className="h-5 w-5 shrink-0 text-amber-600" />
                        </div>

                        <div className="mt-5 rounded-lg border border-slate-200 bg-slate-50 p-4">
                          {selectedFolder ? (
                            <div className="space-y-1">
                              <div className="text-sm font-semibold text-slate-900">
                                {selectedFolder.name}
                              </div>
                              <div className="font-mono text-xs text-slate-500 break-all">
                                ID: {selectedFolder.id}
                              </div>
                              <div className="pt-1 text-xs text-emerald-800 tabular-nums">
                                {loadingPdfs
                                  ? 'Menyenaraikan dokumen PDF...'
                                  : `${pdfs.length} fail PDF sedia disemak`}
                              </div>
                            </div>
                          ) : (
                            <div className="text-sm text-slate-500">
                              Tiada folder dipilih lagi. Klik butang di bawah untuk memilih folder
                              atau tampal pautan folder.
                            </div>
                          )}
                        </div>

                        <form onSubmit={handleQuickFolderSubmit} className="mt-4 flex gap-2">
                          <input
                            type="text"
                            value={folderUrlInput}
                            onChange={(e) => setFolderUrlInput(e.target.value)}
                            placeholder="Atau tampal URL / ID folder Drive..."
                            className="h-10 flex-1 rounded-lg border border-slate-200 px-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
                          />
                          <button
                            type="submit"
                            disabled={!folderUrlInput.trim() || loadingPdfs}
                            className="h-10 shrink-0 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                          >
                            Muatkan
                          </button>
                        </form>
                      </div>

                      <div className="mt-6 flex flex-wrap items-center gap-3 border-t border-slate-100 pt-4">
                        <button
                          type="button"
                          onClick={() => setIsFolderModalOpen(true)}
                          className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-sm font-medium text-white hover:bg-emerald-800 whitespace-nowrap"
                        >
                          <FolderOpen className="h-4 w-4" />
                          <span>Pilih Folder Drive</span>
                        </button>
                        {selectedFolder && token && (
                          <button
                            type="button"
                            onClick={() => void refreshPdfs(selectedFolder.id, token)}
                            disabled={loadingPdfs}
                            className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                          >
                            <RefreshCw
                              className={`h-4 w-4 ${loadingPdfs ? 'animate-spin' : ''}`}
                            />
                            <span>Segar Semula</span>
                          </button>
                        )}
                      </div>
                    </div>

                    {/* Google Sheet Target Panel */}
                    <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-6">
                      <div>
                        <div className="flex items-start justify-between gap-3">
                          <div>
                            <h2 className="text-base font-semibold text-slate-900">
                              Google Sheet Sasaran
                            </h2>
                            <p className="mt-1 text-xs text-slate-500">
                              Pilih hamparan dan tab yang mengandungi Lajur {matchColumnLetter} dan
                              Lajur {targetColumnLetter}.
                            </p>
                          </div>
                          <FileSpreadsheet className="h-5 w-5 shrink-0 text-emerald-700" />
                        </div>

                        <div className="mt-5 rounded-lg border border-slate-200 bg-slate-50 p-4 space-y-3">
                          {spreadsheet ? (
                            <>
                              <div className="flex items-start justify-between gap-2">
                                <div className="min-w-0">
                                  <div className="truncate text-sm font-semibold text-slate-900">
                                    {spreadsheet.title}
                                  </div>
                                  <div className="mt-0.5 text-xs text-slate-500 tabular-nums">
                                    {sheetHeaders.length > 0
                                      ? `${sheetHeaders.length} lajur · ${sheetRows.length} baris rekod`
                                      : 'Tab kosong (belum mempunyai tajuk lajur)'}
                                  </div>
                                </div>
                                <a
                                  href={spreadsheet.spreadsheetUrl}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  className="inline-flex shrink-0 items-center gap-1 text-xs font-medium text-emerald-700 hover:underline whitespace-nowrap"
                                >
                                  <span>Buka</span>
                                  <ExternalLink className="h-3.5 w-3.5" />
                                </a>
                              </div>

                              <div>
                                <label className="mb-1 block text-xs font-medium text-slate-700">
                                  Tab Lembaran
                                </label>
                                <select
                                  value={selectedTab}
                                  onChange={(e) => void handleChangeTab(e.target.value)}
                                  disabled={loadingSheet}
                                  className="h-9 w-full rounded-md border border-slate-200 bg-white px-2.5 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none"
                                >
                                  {spreadsheet.sheets.map((tab) => (
                                    <option key={tab.sheetId} value={tab.title}>
                                      {tab.title}
                                    </option>
                                  ))}
                                </select>
                              </div>
                            </>
                          ) : (
                            <div className="text-sm text-slate-500">
                              Tiada Google Sheet dipilih lagi. Klik &ldquo;Pilih / Cipta
                              Sheet&rdquo; atau tampal pautan hamparan.
                            </div>
                          )}
                        </div>

                        <form onSubmit={handleQuickSheetSubmit} className="mt-4 flex gap-2">
                          <input
                            type="text"
                            value={sheetUrlInput}
                            onChange={(e) => setSheetUrlInput(e.target.value)}
                            placeholder="Atau tampal URL / ID Google Sheet..."
                            className="h-10 flex-1 rounded-lg border border-slate-200 px-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
                          />
                          <button
                            type="submit"
                            disabled={!sheetUrlInput.trim() || loadingSheet}
                            className="h-10 shrink-0 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                          >
                            Buka
                          </button>
                        </form>
                      </div>

                      <div className="mt-6 flex flex-wrap items-center gap-3 border-t border-slate-100 pt-4">
                        <button
                          type="button"
                          onClick={() => setIsSheetModalOpen(true)}
                          className="inline-flex h-10 items-center gap-2 rounded-lg bg-slate-900 px-4 text-sm font-medium text-white hover:bg-slate-800 whitespace-nowrap"
                        >
                          <FileSpreadsheet className="h-4 w-4" />
                          <span>Pilih / Cipta Sheet</span>
                        </button>
                        {spreadsheet && selectedTab && token && (
                          <button
                            type="button"
                            onClick={() =>
                              void refreshSheetTabData(
                                spreadsheet.spreadsheetId,
                                selectedTab,
                                token,
                                false
                              )
                            }
                            disabled={loadingSheet}
                            className="inline-flex h-10 items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                          >
                            <RefreshCw
                              className={`h-4 w-4 ${loadingSheet ? 'animate-spin' : ''}`}
                            />
                            <span>Baca Semula</span>
                          </button>
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Next step callout */}
                  <div className="flex flex-col gap-4 rounded-xl border border-slate-200 bg-white p-6 sm:flex-row sm:items-center sm:justify-between">
                    <div>
                      <h3 className="text-sm font-semibold text-slate-900">
                        Langkah Seterusnya: Pilih & Proses Dokumen PDF
                      </h3>
                      <p className="mt-0.5 text-xs text-slate-500">
                        {selectedFolder && spreadsheet
                          ? `Sedia memadankan PDF daripada "${selectedFolder.name}" ke Lajur ${matchColumnLetter} → ${targetColumnLetter} dalam "${spreadsheet.title}".`
                          : 'Pilih folder Google Drive dan Google Sheet sasaran terlebih dahulu.'}
                      </p>
                    </div>
                    <div className="flex shrink-0 items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setActiveSection('pdfs')}
                        disabled={!selectedFolder}
                        className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-sm font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                      >
                        <span>Lihat Senarai PDF</span>
                        <ArrowRight className="h-4 w-4" />
                      </button>
                    </div>
                  </div>
                </div>
              )}

              {/* SECTION 2: PDF LIST & EXTRACTION */}
              {activeSection === 'pdfs' && (
                <div className="rounded-xl border border-slate-200 bg-white">
                  <div className="flex flex-col gap-4 border-b border-slate-200 p-6 lg:flex-row lg:items-center lg:justify-between">
                    <div>
                      <h2 className="text-base font-semibold text-slate-900">
                        Dokumen PDF dalam Folder
                        {selectedFolder ? `: ${selectedFolder.name}` : ''}
                      </h2>
                      <p className="mt-1 text-xs text-slate-500">
                        {extractionEngine === 'local'
                          ? 'Enjin aktif: Bacaan Teks PDF Tempatan (0 Kuota API · tiada had minit). PDF yang telah diekstrak dikeluarkan automatik daripada senarai menunggu.'
                          : 'Enjin aktif: AI Gemini (untuk PDF imbasan gambar). PDF yang telah diekstrak dikeluarkan automatik daripada senarai menunggu.'}
                      </p>
                    </div>
                    <div className="flex flex-wrap items-center gap-2 shrink-0">
                      <select
                        value={extractionEngine}
                        onChange={(e) =>
                          setExtractionEngine(e.target.value as ExtractionEngine)
                        }
                        disabled={Boolean(batchProgress)}
                        aria-label="Enjin pengekstrakan PDF"
                        className="h-9 rounded-lg border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 focus:border-emerald-700 focus:outline-none disabled:opacity-50"
                      >
                        <option value="local">Enjin: Teks PDF (0 Kuota)</option>
                        <option value="gemini">Enjin: AI Gemini (Imbasan)</option>
                      </select>
                      <button
                        type="button"
                        onClick={handleSelectAllPending}
                        disabled={pendingPdfs.length === 0 || Boolean(batchProgress)}
                        className="h-9 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                      >
                        Pilih Belum Diproses
                      </button>
                      <button
                        type="button"
                        onClick={() => handleRemovePdfs(selectedPdfList)}
                        disabled={selectedPdfList.length === 0 || Boolean(batchProgress)}
                        title="Keluarkan PDF yang dipilih daripada senarai tanpa memadam fail di Google Drive"
                        className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-red-700 hover:border-red-200 hover:bg-red-50 disabled:opacity-50 disabled:text-slate-400 disabled:hover:border-slate-200 disabled:hover:bg-white whitespace-nowrap"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                        <span>Keluarkan PDF ({selectedPdfList.length})</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => void extractFiles(selectedPdfList, { isAuto: false })}
                        disabled={selectedPdfList.length === 0 || Boolean(batchProgress)}
                        className="inline-flex h-9 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                      >
                        {batchProgress ? (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        ) : (
                          <Sparkles className="h-3.5 w-3.5" />
                        )}
                        <span>
                          {syncMode === 'crosscheck'
                            ? `Ekstrak & Padan Lajur ${matchColumnLetter} (${selectedPdfList.length})`
                            : `Ekstrak Data PDF (${selectedPdfList.length})`}
                        </span>
                      </button>
                    </div>
                  </div>

                  {/* Auto-Monitor & Auto-Extract Folder Bar */}
                  {selectedFolder && (
                    <div className="border-b border-slate-200 bg-slate-50 px-6 py-3.5">
                      <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
                        <div className="flex flex-wrap items-center gap-2.5">
                          <button
                            type="button"
                            onClick={() => {
                              setAutoWatchPausedReason(null);
                              setAutoWatchEnabled((prev) => !prev);
                            }}
                            className={`inline-flex h-9 items-center gap-2 rounded-lg px-3.5 text-xs font-medium whitespace-nowrap transition-colors ${
                              autoWatchEnabled
                                ? 'bg-slate-900 text-white hover:bg-slate-800'
                                : 'border border-slate-300 bg-white text-slate-800 hover:bg-slate-100'
                            }`}
                          >
                            {autoWatchEnabled ? (
                              <>
                                <Pause className="h-3.5 w-3.5" />
                                <span>Hentikan Auto-Pantau</span>
                              </>
                            ) : (
                              <>
                                <Play className="h-3.5 w-3.5" />
                                <span>Aktifkan Auto-Pantau Folder</span>
                              </>
                            )}
                          </button>

                          <select
                            value={pollIntervalSec}
                            onChange={(e) => setPollIntervalSec(Number(e.target.value))}
                            aria-label="Sela masa semakan folder automatik"
                            className="h-9 rounded-lg border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 focus:border-emerald-700 focus:outline-none"
                          >
                            <option value={15}>Semak setiap 15 saat</option>
                            <option value={30}>Semak setiap 30 saat</option>
                            <option value={60}>Semak setiap 60 saat</option>
                          </select>

                          <button
                            type="button"
                            onClick={() => void checkFolderForNewPdfs('manual')}
                            disabled={isPollingFolder || Boolean(batchProgress)}
                            className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 whitespace-nowrap"
                          >
                            <RefreshCw
                              className={`h-3.5 w-3.5 ${isPollingFolder ? 'animate-spin' : ''}`}
                            />
                            <span>Semak Folder Sekarang</span>
                          </button>

                          {syncMode === 'crosscheck' && (
                            <label
                              className={`inline-flex h-9 cursor-pointer items-center gap-2 rounded-lg border px-3 text-xs font-medium whitespace-nowrap transition-colors ${
                                autoWriteTargetEnabled
                                  ? 'border-emerald-700 bg-emerald-50 text-emerald-900'
                                  : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-100'
                              }`}
                              title={`Tulis terus ke Lajur ${targetColumnLetter} selepas ekstrak jika padanan Lajur ${matchColumnLetter} unik & sel Lajur ${targetColumnLetter} masih kosong`}
                            >
                              <input
                                type="checkbox"
                                checked={autoWriteTargetEnabled}
                                onChange={(e) => setAutoWriteTargetEnabled(e.target.checked)}
                                className="h-3.5 w-3.5 rounded border-slate-300 text-emerald-700 focus:ring-emerald-700"
                              />
                              <span>Auto-tulis ke Lajur {targetColumnLetter}</span>
                            </label>
                          )}

                          {pendingPdfs.length > 0 && (
                            <button
                              type="button"
                              onClick={handleMarkAllPendingProcessed}
                              disabled={Boolean(batchProgress)}
                              className="h-9 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 whitespace-nowrap"
                              title="Tanda semua PDF sedia ada sebagai selesai supaya hanya PDF baharu yang masuk selepas ini akan diekstrak secara automatik"
                            >
                              Abai Sedia Ada ({pendingPdfs.length})
                            </button>
                          )}

                          {pdfFilter === 'extracted' && extractedPdfsCount > 0 && (
                            <button
                              type="button"
                              onClick={() => handleClearFolderProcessedHistory('extracted')}
                              disabled={Boolean(batchProgress)}
                              className="h-9 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 whitespace-nowrap"
                            >
                              Pulihkan Semua Diekstrak
                            </button>
                          )}

                          {pdfFilter === 'removed' && removedPdfsCount > 0 && (
                            <button
                              type="button"
                              onClick={() => handleClearFolderProcessedHistory('removed')}
                              disabled={Boolean(batchProgress)}
                              className="h-9 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 whitespace-nowrap"
                            >
                              Pulihkan Semua Dikeluarkan
                            </button>
                          )}
                        </div>

                        <div className="text-xs text-slate-600 tabular-nums">
                          {autoWatchEnabled ? (
                            <span className="font-medium text-emerald-700">
                              Auto-pantau aktif (fail baharu diproses automatik
                              {autoWriteTargetEnabled && syncMode === 'crosscheck'
                                ? ` + auto-tulis Lajur ${targetColumnLetter}`
                                : ''}
                              )
                              {lastFolderCheckAt ? ` · Semakan terakhir: ${lastFolderCheckAt}` : ''}
                            </span>
                          ) : (
                            <span>
                              Auto-pantau tidak aktif
                              {autoWriteTargetEnabled && syncMode === 'crosscheck'
                                ? ` · Auto-tulis Lajur ${targetColumnLetter} aktif`
                                : ''}
                              {lastFolderCheckAt ? ` · Semakan terakhir: ${lastFolderCheckAt}` : ''}
                            </span>
                          )}
                        </div>
                      </div>

                      {autoWatchPausedReason && (
                        <div className="mt-2.5 flex items-center justify-between gap-3 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900">
                          <span>{autoWatchPausedReason}</span>
                          <button
                            type="button"
                            onClick={() => setAutoWatchPausedReason(null)}
                            className="shrink-0 font-medium underline underline-offset-2"
                          >
                            Tutup
                          </button>
                        </div>
                      )}
                    </div>
                  )}

                  {/* Filter & Search Toolbar */}
                  <div className="flex flex-col gap-3 border-b border-slate-100 bg-slate-50/70 px-6 py-3 sm:flex-row sm:items-center sm:justify-between">
                    <div className="relative flex-1 sm:max-w-xs">
                      <Search className="pointer-events-none absolute top-1/2 left-3 h-4 w-4 -translate-y-1/2 text-slate-400" />
                      <input
                        type="text"
                        value={pdfSearch}
                        onChange={(e) => setPdfSearch(e.target.value)}
                        placeholder="Cari nama fail PDF..."
                        className="h-9 w-full rounded-lg border border-slate-200 bg-white pr-3 pl-9 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
                      />
                    </div>

                    <div className="flex items-center gap-1 overflow-x-auto rounded-lg bg-slate-200/70 p-1">
                      {(
                        [
                          ['pending', `Belum Diekstrak (${pendingPdfs.length})`],
                          ['extracted', `Telah Diekstrak (${extractedPdfsCount})`],
                          ['in_sheet', `Selesai di Sheet (${inSheetPdfsCount})`],
                          ['removed', `Dikeluarkan (${removedPdfsCount})`],
                          ['all', `Semua (${pdfs.length})`],
                        ] as const
                      ).map(([val, label]) => (
                        <button
                          key={val}
                          type="button"
                          onClick={() => setPdfFilter(val)}
                          className={`rounded-md px-2.5 py-1 text-xs font-medium whitespace-nowrap transition-colors ${
                            pdfFilter === val
                              ? 'bg-white text-slate-900 shadow-sm'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          {label}
                        </button>
                      ))}
                    </div>
                  </div>

                  {/* Batch Progress Notice */}
                  {batchProgress && (
                    <div
                      className={`flex items-center justify-between gap-4 border-b px-6 py-3 text-xs ${
                        batchProgress.waitingSeconds
                          ? 'border-amber-200 bg-amber-50 text-amber-900'
                          : 'border-emerald-200 bg-emerald-50 text-emerald-900'
                      }`}
                    >
                      <div className="flex items-center gap-2.5 min-w-0">
                        <Loader2
                          className={`h-4 w-4 shrink-0 animate-spin ${
                            batchProgress.waitingSeconds ? 'text-amber-700' : 'text-emerald-700'
                          }`}
                        />
                        <span className="truncate font-medium">
                          {batchProgress.statusText
                            ? batchProgress.statusText
                            : `Memproses fail ${batchProgress.current} daripada ${batchProgress.total}: ${batchProgress.currentFileName}`}
                        </span>
                      </div>
                      <div className="flex items-center gap-3 shrink-0">
                        <span className="font-mono font-semibold tabular-nums">
                          {batchProgress.current}/{batchProgress.total} (
                          {Math.round((batchProgress.current / batchProgress.total) * 100)}%)
                        </span>
                        <button
                          type="button"
                          onClick={() => {
                            cancelBatchRef.current = true;
                          }}
                          className="rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                        >
                          Henti
                        </button>
                      </div>
                    </div>
                  )}

                  {/* PDF Table */}
                  {!selectedFolder ? (
                    <div className="p-12 text-center">
                      <p className="text-sm font-medium text-slate-800">
                        Folder Google Drive belum dipilih
                      </p>
                      <p className="mt-1 text-xs text-slate-500">
                        Pilih folder sumber PDF terlebih dahulu untuk melihat senarai fail.
                      </p>
                      <button
                        type="button"
                        onClick={() => setIsFolderModalOpen(true)}
                        className="mt-4 inline-flex h-9 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800"
                      >
                        <FolderOpen className="h-4 w-4" />
                        <span>Pilih Folder Drive</span>
                      </button>
                    </div>
                  ) : loadingPdfs ? (
                    <div className="flex items-center justify-center gap-2 py-14 text-sm text-slate-500">
                      <Loader2 className="h-4 w-4 animate-spin text-emerald-700" />
                      <span>Memuatkan senarai dokumen PDF...</span>
                    </div>
                  ) : filteredPdfs.length === 0 ? (
                    <div className="p-12 text-center text-sm text-slate-500">
                      {pdfs.length === 0 ? (
                        'Tiada dokumen PDF ditemui dalam folder ini.'
                      ) : pdfFilter === 'pending' && !pdfSearch.trim() ? (
                        <div className="space-y-3">
                          <p className="font-medium text-slate-700">
                            Tiada PDF menunggu. Semua {pdfs.length} fail dalam folder telah diekstrak dan dikeluarkan daripada senarai ini.
                          </p>
                          <div className="flex flex-wrap items-center justify-center gap-2">
                            {previewCount > 0 && (
                              <button
                                type="button"
                                onClick={() => setActiveSection('preview')}
                                className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800"
                              >
                                <Table2 className="h-3.5 w-3.5" />
                                <span>Semak 03. Padanan & Sheet ({previewCount})</span>
                              </button>
                            )}
                            {extractedPdfsCount > 0 && (
                              <button
                                type="button"
                                onClick={() => setPdfFilter('extracted')}
                                className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
                              >
                                <span>Lihat Fail Telah Diekstrak ({extractedPdfsCount})</span>
                              </button>
                            )}
                          </div>
                        </div>
                      ) : (
                        'Tiada dokumen PDF sepadan dengan carian atau penapis semasa.'
                      )}
                    </div>
                  ) : (
                    <div className="overflow-x-auto">
                      <table className="w-full min-w-[740px] border-collapse text-left text-sm">
                        <thead>
                          <tr className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                            <th className="w-12 px-4 py-2.5">
                              <input
                                type="checkbox"
                                checked={
                                  filteredPdfs.length > 0 &&
                                  filteredPdfs.every((p) => selectedPdfIds[p.id])
                                }
                                onChange={(e) => {
                                  const checked = e.target.checked;
                                  const next = { ...selectedPdfIds };
                                  for (const p of filteredPdfs) {
                                    next[p.id] = checked;
                                  }
                                  setSelectedPdfIds(next);
                                }}
                                aria-label="Pilih semua fail PDF yang dipaparkan"
                                className="h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-700"
                              />
                            </th>
                            <th className="px-3 py-2.5">Nama Dokumen PDF</th>
                            <th className="w-28 px-3 py-2.5 text-right">Saiz</th>
                            <th className="w-32 px-3 py-2.5">Tarikh Ubah</th>
                            <th className="w-44 px-3 py-2.5">Status</th>
                            <th className="w-60 px-4 py-2.5 text-right">Tindakan</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {filteredPdfs.map((pdf) => {
                            const completed = isPdfAlreadyCompleted(pdf);
                            const extracted = isPdfExtracted(pdf);
                            const removed = isPdfRemoved(pdf);
                            const exStatus = extractionStatusMap[pdf.id];
                            const isExtracting = exStatus?.state === 'extracting';

                            return (
                              <tr key={pdf.id} className="hover:bg-slate-50/80">
                                <td className="px-4 py-2.5">
                                  <input
                                    type="checkbox"
                                    checked={Boolean(selectedPdfIds[pdf.id])}
                                    onChange={(e) =>
                                      setSelectedPdfIds((prev) => ({
                                        ...prev,
                                        [pdf.id]: e.target.checked,
                                      }))
                                    }
                                    disabled={Boolean(batchProgress)}
                                    aria-label={`Pilih ${pdf.name}`}
                                    className="h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-700"
                                  />
                                </td>
                                <td className="px-3 py-2.5">
                                  <div className="flex items-center gap-2 min-w-0">
                                    <FileText className="h-4 w-4 shrink-0 text-red-600" />
                                    <span className="truncate font-medium text-slate-900">
                                      {pdf.name}
                                    </span>
                                    {pdf.webViewLink && (
                                      <a
                                        href={pdf.webViewLink}
                                        target="_blank"
                                        rel="noopener noreferrer"
                                        className="shrink-0 text-slate-400 hover:text-slate-700"
                                        title="Pratonton di Google Drive"
                                      >
                                        <ExternalLink className="h-3.5 w-3.5" />
                                      </a>
                                    )}
                                  </div>
                                  {exStatus?.state === 'error' && exStatus.message && (
                                    <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-red-700">
                                      <span>{exStatus.message}</span>
                                      {extractionEngine === 'local' && (
                                        <button
                                          type="button"
                                          onClick={() =>
                                            void extractFiles([pdf], {
                                              isAuto: false,
                                              engineOverride: 'gemini',
                                            })
                                          }
                                          disabled={Boolean(batchProgress)}
                                          className="inline-flex items-center gap-1 rounded border border-amber-300 bg-amber-50 px-2 py-0.5 text-[11px] font-medium text-amber-900 hover:bg-amber-100 disabled:opacity-50"
                                        >
                                          <Sparkles className="h-3 w-3" />
                                          <span>Imbas Fail Ini Guna AI</span>
                                        </button>
                                      )}
                                    </div>
                                  )}
                                  {exStatus?.state === 'done' && exStatus.summary && (
                                    <div className="mt-0.5 truncate text-xs text-slate-500">
                                      {exStatus.summary}
                                    </div>
                                  )}
                                </td>
                                <td className="px-3 py-2.5 text-right font-mono text-xs text-slate-600 tabular-nums">
                                  {formatBytes(pdf.size)}
                                </td>
                                <td className="px-3 py-2.5 text-xs text-slate-600 tabular-nums">
                                  {formatDateShort(pdf.modifiedTime)}
                                </td>
                                <td className="px-3 py-2.5 text-xs">
                                  {isExtracting ? (
                                    <span className="inline-flex items-center gap-1.5 font-medium text-amber-700">
                                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                                      <span>Mengekstrak...</span>
                                    </span>
                                  ) : exStatus?.state === 'error' ? (
                                    <span className="inline-flex items-center gap-1.5 font-medium text-red-700">
                                      <AlertCircle className="h-3.5 w-3.5" />
                                      <span>Ralat Ekstrak</span>
                                    </span>
                                  ) : completed ? (
                                    <span className="inline-flex items-center gap-1.5 font-medium text-emerald-700">
                                      <CheckCircle2 className="h-3.5 w-3.5" />
                                      <span>Dikemaskini di Sheet</span>
                                    </span>
                                  ) : extracted ? (
                                    <span className="inline-flex items-center gap-1.5 font-medium text-emerald-700">
                                      <CheckCircle2 className="h-3.5 w-3.5" />
                                      <span>Telah Diekstrak</span>
                                    </span>
                                  ) : removed ? (
                                    <span className="text-slate-500">Dikeluarkan</span>
                                  ) : (
                                    <span className="text-slate-500">Belum Diproses</span>
                                  )}
                                </td>
                                <td className="px-4 py-2.5 text-right">
                                  <div className="inline-flex items-center justify-end gap-1.5">
                                    {(extracted || removed) && (
                                      <button
                                        type="button"
                                        onClick={() => handleRestorePdf(pdf.id)}
                                        disabled={Boolean(batchProgress)}
                                        title="Kembalikan ke senarai Belum Diekstrak"
                                        className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                                      >
                                        <RotateCcw className="h-3 w-3" />
                                        <span>Pulihkan</span>
                                      </button>
                                    )}
                                    <button
                                      type="button"
                                      onClick={() => void extractFiles([pdf], { isAuto: false })}
                                      disabled={Boolean(batchProgress)}
                                      className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                                    >
                                      {extracted ? 'Ekstrak Semula' : 'Ekstrak'}
                                    </button>
                                    {!removed && (
                                      <button
                                        type="button"
                                        onClick={() => handleRemovePdfs([pdf])}
                                        disabled={Boolean(batchProgress)}
                                        title="Keluarkan PDF daripada senarai (fail di Google Drive tidak dipadam)"
                                        className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-xs font-medium text-red-700 hover:border-red-200 hover:bg-red-50 disabled:opacity-50 whitespace-nowrap"
                                      >
                                        <Trash2 className="h-3 w-3" />
                                        <span>Keluarkan</span>
                                      </button>
                                    )}
                                  </div>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              )}

              {/* SECTION 3: PREVIEW & GOOGLE SHEET VIEW */}
              {activeSection === 'preview' && (
                <div className="rounded-xl border border-slate-200 bg-white">
                  <div className="flex flex-col gap-4 border-b border-slate-200 p-6 lg:flex-row lg:items-center lg:justify-between">
                    <div>
                      <h2 className="text-base font-semibold text-slate-900">
                        {syncMode === 'crosscheck'
                          ? `Padanan Lajur ${matchColumnLetter} → Lengkapkan Lajur ${targetColumnLetter}`
                          : 'Pratonton Data & Rekod Google Sheet'}
                      </h2>
                      <p className="mt-1 text-xs text-slate-500">
                        {syncMode === 'crosscheck'
                          ? `Jika ID Hakmilik Lama (PDF) sama dengan ID Hakmilik di Lajur ${matchColumnLetter}, sahkan ID Hakmilik Baru untuk diisi di Lajur ${targetColumnLetter}.`
                          : 'Sunting sebarang sel secara terus sebelum menekan butang kemas kini ke Google Sheet.'}
                      </p>
                    </div>

                    <div className="flex flex-wrap items-center gap-2 shrink-0">
                      <div className="inline-flex rounded-lg bg-slate-100 p-1">
                        <button
                          type="button"
                          onClick={() => setPreviewMode('new')}
                          className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors ${
                            previewMode === 'new'
                              ? 'bg-white text-slate-900 shadow-sm'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          {syncMode === 'crosscheck'
                            ? `Hasil Padanan (${unsyncedCrossCheckRows.length})`
                            : `Data Baharu (${unsyncedAppendRows.length})`}
                        </button>
                        <button
                          type="button"
                          onClick={() => setPreviewMode('existing')}
                          className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors ${
                            previewMode === 'existing'
                              ? 'bg-white text-slate-900 shadow-sm'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          Rekod dalam Sheet ({sheetRows.length})
                        </button>
                      </div>

                      {previewMode === 'new' && (
                        <>
                          <button
                            type="button"
                            onClick={handleExportCsv}
                            disabled={previewCount === 0}
                            className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                          >
                            <Download className="h-3.5 w-3.5" />
                            <span>CSV</span>
                          </button>

                          {syncMode === 'crosscheck' ? (
                            <button
                              type="button"
                              onClick={() => setIsConfirmWriteOpen(true)}
                              disabled={
                                readyCrossCheckUpdates.length === 0 ||
                                !spreadsheet ||
                                !selectedTab
                              }
                              className="inline-flex h-9 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                            >
                              <FileSpreadsheet className="h-3.5 w-3.5" />
                              <span>
                                Lengkapkan Lajur {targetColumnLetter} ({readyCrossCheckUpdates.length})
                              </span>
                            </button>
                          ) : (
                            <button
                              type="button"
                              onClick={() => setIsConfirmWriteOpen(true)}
                              disabled={
                                unsyncedAppendRows.length === 0 || !spreadsheet || !selectedTab
                              }
                              className="inline-flex h-9 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                            >
                              <FileSpreadsheet className="h-3.5 w-3.5" />
                              <span>
                                Kemas Kini Google Sheet ({unsyncedAppendRows.length})
                              </span>
                            </button>
                          )}
                        </>
                      )}
                    </div>
                  </div>

                  {previewMode === 'new' ? (
                    syncMode === 'crosscheck' ? (
                      <>
                        {!spreadsheet && (
                          <div className="border-b border-amber-200 bg-amber-50 px-6 py-3 text-xs text-amber-800">
                            Google Sheet sasaran belum dipilih. Pilih Sheet di bahagian &ldquo;Sumber
                            & Sasaran&rdquo; supaya padanan Lajur {matchColumnLetter} dapat dibuat.
                          </div>
                        )}

                        {unsyncedCrossCheckRows.length > 0 && (
                          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 bg-slate-50/70 px-6 py-3">
                            <div className="flex items-center gap-1 overflow-x-auto rounded-lg bg-slate-200/70 p-1">
                              {(
                                [
                                  ['all', 'Semua'],
                                  ['ready', `Sedia Isi Lajur ${targetColumnLetter}`],
                                  ['unmatched', `Tiada Padanan ${matchColumnLetter}`],
                                  ['filled', `Lajur ${targetColumnLetter} Terisi`],
                                ] as const
                              ).map(([val, label]) => (
                                <button
                                  key={val}
                                  type="button"
                                  onClick={() => setCrossCheckFilter(val)}
                                  className={`rounded-md px-2.5 py-1 text-xs font-medium whitespace-nowrap transition-colors ${
                                    crossCheckFilter === val
                                      ? 'bg-white text-slate-900 shadow-sm'
                                      : 'text-slate-600 hover:text-slate-900'
                                  }`}
                                >
                                  {label}
                                </button>
                              ))}
                            </div>

                            <label className="flex cursor-pointer items-center gap-2 text-xs text-slate-700">
                              <input
                                type="checkbox"
                                checked={skipExistingTarget}
                                onChange={(e) => setSkipExistingTarget(e.target.checked)}
                                className="h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-700"
                              />
                              <span>Langkau baris yang Lajur {targetColumnLetter} sudah terisi</span>
                            </label>
                          </div>
                        )}

                        {unsyncedCrossCheckRows.length === 0 ? (
                          <div className="p-12 text-center">
                            <p className="text-sm font-medium text-slate-800">
                              Tiada hasil semakan silang PDF menunggu kemas kini
                            </p>
                            <p className="mt-1 text-xs text-slate-500">
                              Pilih dokumen PDF di &ldquo;Senarai PDF&rdquo; dan jalankan
                              pengekstrakan untuk memadankan Lajur {matchColumnLetter} serta
                              mendapatkan ID Hakmilik Baru bagi Lajur {targetColumnLetter}.
                            </p>
                            <button
                              type="button"
                              onClick={() => setActiveSection('pdfs')}
                              className="mt-4 h-9 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800"
                            >
                              Buka Senarai PDF
                            </button>
                          </div>
                        ) : (
                          <>
                            <div className="overflow-x-auto">
                              <table className="w-full min-w-[1040px] border-collapse text-left text-xs">
                                <thead>
                                  <tr className="border-b border-slate-200 bg-slate-50 font-medium text-slate-600">
                                    <th className="w-10 px-3 py-2.5 text-center">#</th>
                                    <th className="w-56 px-3 py-2.5">Fail PDF & Bukti</th>
                                    <th className="w-48 px-3 py-2.5">
                                      ID Hakmilik Lama (PDF)
                                    </th>
                                    <th className="w-64 px-3 py-2.5">
                                      Padanan Lajur {matchColumnLetter} di Sheet
                                    </th>
                                    <th className="w-36 px-3 py-2.5">
                                      Semasa ({targetColumnLetter})
                                    </th>
                                    <th className="w-48 px-3 py-2.5">
                                      ID Hakmilik Baru (Lajur {targetColumnLetter})
                                    </th>
                                    <th className="w-36 px-3 py-2.5">Status</th>
                                    <th className="w-14 px-3 py-2.5 text-right">Padam</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {filteredCrossCheckRows.map((row, idx) => {
                                    const isMatched = row.matchedSheetRowNumber !== null;
                                    const matchedRowArr = isMatched
                                      ? sheetRows[row.matchedSheetRowNumber! - 2] ?? []
                                      : [];
                                    const currentTargetVal = isMatched
                                      ? String(matchedRowArr[targetColIndex] ?? '').trim()
                                      : '';
                                    const isProtected =
                                      isMatched &&
                                      currentTargetVal.length > 0 &&
                                      skipExistingTarget;
                                    const hasNewId = row.newHakmilikId.trim().length > 0;

                                    return (
                                      <tr key={row.rowKey} className="hover:bg-slate-50/70 align-top">
                                        <td className="px-3 py-3 text-center font-mono text-slate-400 tabular-nums">
                                          {idx + 1}
                                        </td>
                                        <td className="px-3 py-2.5">
                                          <div className="font-medium text-slate-900 break-words">
                                            {row.fileName}
                                          </div>
                                          {row.evidence && (
                                            <div className="mt-1 text-[11px] leading-snug text-slate-500">
                                              {row.evidence}
                                            </div>
                                          )}
                                          <div className="mt-1.5 flex flex-wrap items-center gap-2">
                                            {row.rawTextPreview && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  setExpandedTextRowKeys((prev) => ({
                                                    ...prev,
                                                    [row.rowKey]: !prev[row.rowKey],
                                                  }))
                                                }
                                                className="rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-100"
                                              >
                                                {expandedTextRowKeys[row.rowKey]
                                                  ? 'Tutup teks PDF'
                                                  : 'Lihat teks PDF'}
                                              </button>
                                            )}
                                            {row.extractionEngineUsed !== 'gemini' && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  void extractFiles(
                                                    [{ id: row.fileId, name: row.fileName }],
                                                    { isAuto: false, engineOverride: 'gemini' }
                                                  )
                                                }
                                                disabled={Boolean(batchProgress)}
                                                className="inline-flex items-center gap-1 rounded border border-amber-200 bg-amber-50 px-2 py-0.5 text-[11px] font-medium text-amber-900 hover:bg-amber-100 disabled:opacity-50"
                                              >
                                                <Sparkles className="h-3 w-3" />
                                                <span>Imbas Guna AI (1 Fail)</span>
                                              </button>
                                            )}
                                          </div>
                                          {expandedTextRowKeys[row.rowKey] && row.rawTextPreview && (
                                            <div className="mt-2 rounded border border-slate-200 bg-slate-50 p-2 text-[11px]">
                                              {row.candidateTokens &&
                                                row.candidateTokens.length > 0 && (
                                                  <div className="mb-2 border-b border-slate-200 pb-2">
                                                    <div className="mb-1 font-medium text-slate-700">
                                                      Kod dikesan (klik untuk isi):
                                                    </div>
                                                    <div className="flex flex-wrap gap-1.5">
                                                      {row.candidateTokens.slice(0, 10).map((tok) => (
                                                        <div
                                                          key={tok}
                                                          className="inline-flex items-center gap-1 rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10px] text-slate-800"
                                                        >
                                                          <span>{tok}</span>
                                                          <button
                                                            type="button"
                                                            onClick={() => {
                                                              const matched = findBestSheetRowMatch(
                                                                tok,
                                                                row.alternativeIdentifiers,
                                                                row.fileName,
                                                                sheetRows,
                                                                matchColIndex,
                                                                matchColumnLetter
                                                              );
                                                              handleUpdateCrossCheckRow(row.rowKey, {
                                                                extractedMatchValue: tok,
                                                                matchedSheetRowNumber:
                                                                  matched.rowNumber,
                                                                matchedReason: matched.reason,
                                                              });
                                                            }}
                                                            className="rounded bg-slate-100 px-1 py-0.5 text-[10px] font-sans font-medium text-slate-700 hover:bg-slate-200"
                                                          >
                                                            Lama
                                                          </button>
                                                          <button
                                                            type="button"
                                                            onClick={() =>
                                                              handleUpdateCrossCheckRow(row.rowKey, {
                                                                newHakmilikId: tok,
                                                              })
                                                            }
                                                            className="rounded bg-emerald-50 px-1 py-0.5 text-[10px] font-sans font-medium text-emerald-800 hover:bg-emerald-100"
                                                          >
                                                            Baru
                                                          </button>
                                                        </div>
                                                      ))}
                                                    </div>
                                                  </div>
                                                )}
                                              <pre className="max-h-40 overflow-y-auto whitespace-pre-wrap break-words font-mono text-[10px] leading-relaxed text-slate-600">
                                                {row.rawTextPreview}
                                              </pre>
                                            </div>
                                          )}
                                        </td>
                                        <td className="px-2.5 py-2.5">
                                          <div className="flex gap-1">
                                            <input
                                              type="text"
                                              value={row.extractedMatchValue}
                                              onChange={(e) =>
                                                handleUpdateCrossCheckRow(row.rowKey, {
                                                  extractedMatchValue: e.target.value,
                                                })
                                              }
                                              placeholder="Tiada rujukan"
                                              className="h-8 w-full rounded border border-slate-200 bg-white px-2 text-xs text-slate-900 focus:border-emerald-700 focus:outline-none"
                                            />
                                            <button
                                              type="button"
                                              onClick={() => handleRematchRow(row)}
                                              title="Padan semula dengan Lajur D"
                                              className="h-8 shrink-0 rounded border border-slate-200 bg-white px-2 text-slate-600 hover:bg-slate-50 hover:text-slate-900"
                                            >
                                              <RefreshCw className="h-3 w-3" />
                                            </button>
                                            <button
                                              type="button"
                                              onClick={() => handleSwapOldNewRow(row)}
                                              title="Tukar ID Hakmilik Lama ↔ Baru dan padan semula"
                                              className="h-8 shrink-0 rounded border border-slate-200 bg-white px-2 text-slate-600 hover:bg-slate-50 hover:text-slate-900"
                                            >
                                              <ArrowLeftRight className="h-3 w-3" />
                                            </button>
                                          </div>
                                          {row.alternativeIdentifiers.length > 0 && (
                                            <div className="mt-1 truncate text-[11px] text-slate-400">
                                              Lain: {row.alternativeIdentifiers.slice(0, 3).join(', ')}
                                            </div>
                                          )}
                                        </td>
                                        <td className="px-2.5 py-2.5">
                                          {sheetRowOptions.length <= 500 ? (
                                            <select
                                              value={row.matchedSheetRowNumber ?? ''}
                                              onChange={(e) => {
                                                const val = e.target.value;
                                                const rowNum = val ? Number(val) : null;
                                                handleUpdateCrossCheckRow(row.rowKey, {
                                                  matchedSheetRowNumber: rowNum,
                                                  matchedReason: rowNum
                                                    ? `Dipilih secara manual (Baris ${rowNum})`
                                                    : `Tiada padanan dipilih`,
                                                });
                                              }}
                                              className="h-8 w-full rounded border border-slate-200 bg-white px-2 text-xs text-slate-900 focus:border-emerald-700 focus:outline-none"
                                            >
                                              <option value="">-- Tiada padanan (Pilih baris) --</option>
                                              {sheetRowOptions.map((opt) => (
                                                <option key={opt.rowNumber} value={opt.rowNumber}>
                                                  Baris {opt.rowNumber} — {opt.matchVal || '(kosong)'}
                                                </option>
                                              ))}
                                            </select>
                                          ) : (
                                            <div className="space-y-1">
                                              <div className="flex items-center gap-1.5">
                                                <span className="text-[11px] text-slate-500 whitespace-nowrap">
                                                  Baris:
                                                </span>
                                                <input
                                                  type="number"
                                                  min={2}
                                                  max={sheetRows.length + 1}
                                                  value={row.matchedSheetRowNumber ?? ''}
                                                  onChange={(e) => {
                                                    const raw = e.target.value;
                                                    if (!raw) {
                                                      handleUpdateCrossCheckRow(row.rowKey, {
                                                        matchedSheetRowNumber: null,
                                                        matchedReason: 'Tiada padanan dipilih',
                                                      });
                                                      return;
                                                    }
                                                    const num = Number(raw);
                                                    if (
                                                      Number.isInteger(num) &&
                                                      num >= 2 &&
                                                      num <= sheetRows.length + 1
                                                    ) {
                                                      handleUpdateCrossCheckRow(row.rowKey, {
                                                        matchedSheetRowNumber: num,
                                                        matchedReason: `Dipilih secara manual (Baris ${num})`,
                                                      });
                                                    }
                                                  }}
                                                  placeholder="No. baris"
                                                  className="h-8 w-24 rounded border border-slate-200 bg-white px-2 font-mono text-xs text-slate-900 focus:border-emerald-700 focus:outline-none"
                                                />
                                                <span className="truncate text-xs font-medium text-slate-800">
                                                  {isMatched
                                                    ? String(matchedRowArr[matchColIndex] ?? '').trim() ||
                                                      '(kosong)'
                                                    : 'Tiada padanan'}
                                                </span>
                                              </div>
                                            </div>
                                          )}
                                          <div className="mt-1 text-[11px] text-slate-500">
                                            {row.matchedReason}
                                          </div>
                                        </td>
                                        <td className="px-3 py-3 font-mono text-slate-600">
                                          {isMatched ? (
                                            currentTargetVal || (
                                              <span className="text-slate-400">(kosong)</span>
                                            )
                                          ) : (
                                            <span className="text-slate-300">-</span>
                                          )}
                                        </td>
                                        <td className="px-2.5 py-2.5">
                                          <input
                                            type="text"
                                            value={row.newHakmilikId}
                                            onChange={(e) =>
                                              handleUpdateCrossCheckRow(row.rowKey, {
                                                newHakmilikId: e.target.value,
                                              })
                                            }
                                            placeholder="ID Hakmilik Baru..."
                                            className="h-8 w-full rounded border border-slate-200 bg-white px-2 font-mono text-xs font-medium text-emerald-900 focus:border-emerald-700 focus:outline-none"
                                          />
                                        </td>
                                        <td className="px-3 py-3">
                                          {!isMatched ? (
                                            <span className="inline-flex items-center gap-1 font-medium text-amber-700">
                                              <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                                              <span>Tiada Padanan</span>
                                            </span>
                                          ) : !hasNewId ? (
                                            <span className="inline-flex items-center gap-1 font-medium text-red-700">
                                              <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                                              <span>ID Baru Kosong</span>
                                            </span>
                                          ) : isProtected ? (
                                            <span className="inline-flex items-center gap-1 font-medium text-slate-600">
                                              <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                                              <span>Dilangkau (Terisi)</span>
                                            </span>
                                          ) : (
                                            <span className="inline-flex items-center gap-1 font-medium text-emerald-700">
                                              <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                                              <span>
                                                Sedia ({targetColumnLetter}
                                                {row.matchedSheetRowNumber})
                                              </span>
                                            </span>
                                          )}
                                        </td>
                                        <td className="px-3 py-2.5 text-right">
                                          <button
                                            type="button"
                                            onClick={() => handleDeleteCrossCheckRow(row.rowKey)}
                                            className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600"
                                            aria-label="Padam baris padanan"
                                          >
                                            <Trash2 className="h-3.5 w-3.5" />
                                          </button>
                                        </td>
                                      </tr>
                                    );
                                  })}
                                </tbody>
                              </table>
                            </div>
                            <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 bg-slate-50 px-6 py-3">
                              <span className="text-xs text-slate-600 tabular-nums">
                                {readyCrossCheckUpdates.length} daripada{' '}
                                {unsyncedCrossCheckRows.length} rekod sedia untuk ditulis ke Lajur{' '}
                                {targetColumnLetter}.
                              </span>
                              <div className="flex items-center gap-4">
                                <button
                                  type="button"
                                  onClick={handleRematchAll}
                                  disabled={sheetRows.length === 0}
                                  className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-800 hover:underline disabled:opacity-50"
                                >
                                  <RefreshCw className="h-3.5 w-3.5" />
                                  <span>Padan Semula Semua</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={handleSwapOldNewAll}
                                  className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 hover:underline"
                                >
                                  <ArrowLeftRight className="h-3.5 w-3.5" />
                                  <span>Tukar Lama ↔ Baru Semua</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() =>
                                    setCrossCheckRows((prev) => prev.filter((r) => r.synced))
                                  }
                                  className="text-xs font-medium text-red-700 hover:underline"
                                >
                                  Kosongkan Semua Pratonton
                                </button>
                              </div>
                            </div>
                          </>
                        )}
                      </>
                    ) : (
                      /* Append Mode Preview */
                      <>
                        {!spreadsheet && (
                          <div className="border-b border-amber-200 bg-amber-50 px-6 py-3 text-xs text-amber-800">
                            Google Sheet sasaran belum dipilih. Pilih atau cipta Sheet di bahagian
                            &ldquo;Sumber & Sasaran&rdquo; sebelum mengemas kini data.
                          </div>
                        )}

                        {unsyncedAppendRows.length === 0 ? (
                          <div className="p-12 text-center">
                            <p className="text-sm font-medium text-slate-800">
                              Tiada baris baharu menunggu untuk dikemaskini
                            </p>
                            <p className="mt-1 text-xs text-slate-500">
                              Pergi ke senarai PDF dan ekstrak dokumen untuk melihat hasil di sini,
                              atau tambah entri manual.
                            </p>
                            <div className="mt-4 flex items-center justify-center gap-2">
                              <button
                                type="button"
                                onClick={() => setActiveSection('pdfs')}
                                className="h-9 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800"
                              >
                                Buka Senarai PDF
                              </button>
                              <button
                                type="button"
                                onClick={handleAddManualRow}
                                className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
                              >
                                <Plus className="h-3.5 w-3.5" />
                                <span>Tambah Baris Manual</span>
                              </button>
                            </div>
                          </div>
                        ) : (
                          <>
                            <div className="overflow-x-auto">
                              <table className="w-full min-w-[900px] border-collapse text-left text-xs">
                                <thead>
                                  <tr className="border-b border-slate-200 bg-slate-50 font-medium text-slate-600">
                                    <th className="w-10 px-3 py-2.5 text-center">#</th>
                                    {displayHeaders.map((header) => (
                                      <th key={header} className="min-w-[140px] px-2.5 py-2.5">
                                        {header}
                                      </th>
                                    ))}
                                    <th className="w-14 px-3 py-2.5 text-right">Padam</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {unsyncedAppendRows.map((row, idx) => (
                                    <tr key={row.rowKey} className="hover:bg-slate-50/70">
                                      <td className="px-3 py-2 text-center font-mono text-slate-400 tabular-nums">
                                        {idx + 1}
                                      </td>
                                      {displayHeaders.map((header) => (
                                        <td key={header} className="px-1.5 py-1.5">
                                          <input
                                            type="text"
                                            value={row.values[header] ?? ''}
                                            onChange={(e) =>
                                              handleCellChange(row.rowKey, header, e.target.value)
                                            }
                                            className="h-8 w-full rounded border border-transparent bg-transparent px-2 text-xs text-slate-900 hover:border-slate-200 focus:border-emerald-700 focus:bg-white focus:outline-none"
                                          />
                                        </td>
                                      ))}
                                      <td className="px-3 py-1.5 text-right">
                                        <button
                                          type="button"
                                          onClick={() => handleDeletePreviewRow(row.rowKey)}
                                          className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600"
                                          aria-label="Padam baris pratonton"
                                        >
                                          <Trash2 className="h-3.5 w-3.5" />
                                        </button>
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                            <div className="flex items-center justify-between border-t border-slate-100 bg-slate-50 px-6 py-3">
                              <button
                                type="button"
                                onClick={handleAddManualRow}
                                className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 hover:text-slate-900"
                              >
                                <Plus className="h-3.5 w-3.5" />
                                <span>Tambah Baris Manual</span>
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  setExtractedRows((prev) => prev.filter((r) => r.synced))
                                }
                                className="text-xs font-medium text-red-700 hover:underline"
                              >
                                Kosongkan Semua Pratonton
                              </button>
                            </div>
                          </>
                        )}
                      </>
                    )
                  ) : (
                    /* LIVE GOOGLE SHEET VIEWER */
                    <>
                      {!spreadsheet ? (
                        <div className="p-12 text-center text-sm text-slate-500">
                          Sila pilih Google Sheet terlebih dahulu untuk melihat rekod sedia ada.
                        </div>
                      ) : loadingSheet ? (
                        <div className="flex items-center justify-center gap-2 py-14 text-sm text-slate-500">
                          <Loader2 className="h-4 w-4 animate-spin text-emerald-700" />
                          <span>Membaca data daripada Google Sheet...</span>
                        </div>
                      ) : sheetHeaders.length === 0 && sheetRows.length === 0 ? (
                        <div className="p-12 text-center text-sm text-slate-500">
                          Tab &ldquo;{selectedTab}&rdquo; masih kosong.
                        </div>
                      ) : (
                        <>
                          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 bg-slate-50/70 px-6 py-3 text-xs">
                            <div className="flex flex-wrap items-center gap-3">
                              <div className="relative">
                                <Search className="pointer-events-none absolute top-1/2 left-2.5 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                                <input
                                  type="text"
                                  value={sheetSearch}
                                  onChange={(e) => setSheetSearch(e.target.value)}
                                  placeholder="Cari dalam Sheet..."
                                  className="h-8 w-52 rounded-md border border-slate-200 bg-white pr-2.5 pl-8 text-xs text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
                                />
                              </div>
                              {syncMode === 'crosscheck' && (
                                <span className="text-slate-600">
                                  Lajur rujukan:{' '}
                                  <span className="font-mono font-semibold text-slate-900">
                                    {matchColumnLetter}
                                  </span>{' '}
                                  ({matchColumnHeaderName}) · Sasaran:{' '}
                                  <span className="font-mono font-semibold text-emerald-800">
                                    {targetColumnLetter}
                                  </span>{' '}
                                  ({targetColumnHeaderName})
                                </span>
                              )}
                            </div>

                            {syncMode === 'crosscheck' && (
                              <label className="flex cursor-pointer items-center gap-2 text-slate-700">
                                <input
                                  type="checkbox"
                                  checked={sheetEmptyTargetOnly}
                                  onChange={(e) => setSheetEmptyTargetOnly(e.target.checked)}
                                  className="h-4 w-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-700"
                                />
                                <span>
                                  Tunjuk baris Lajur {targetColumnLetter} kosong sahaja (
                                  {emptyTargetRowCount})
                                </span>
                              </label>
                            )}
                          </div>

                          <div className="overflow-x-auto">
                            <table className="w-full min-w-[800px] border-collapse text-left text-xs">
                              <thead>
                                <tr className="border-b border-slate-200 bg-slate-50 font-medium text-slate-600">
                                  <th className="w-14 px-3 py-2.5 text-center">Baris</th>
                                  {Array.from(
                                    {
                                      length: Math.max(
                                        sheetHeaders.length,
                                        syncMode === 'crosscheck' ? targetColIndex + 1 : 0
                                      ),
                                    },
                                    (_, i) => {
                                      const colLet = indexToColumnLetter(i);
                                      const isMatch =
                                        syncMode === 'crosscheck' && i === matchColIndex;
                                      const isTarget =
                                        syncMode === 'crosscheck' && i === targetColIndex;
                                      return (
                                        <th
                                          key={`${colLet}_${i}`}
                                          className={`min-w-[130px] px-3 py-2.5 ${
                                            isTarget
                                              ? 'bg-emerald-50 text-emerald-900'
                                              : isMatch
                                              ? 'bg-amber-50 text-amber-900'
                                              : ''
                                          }`}
                                        >
                                          <span className="font-mono text-[11px] opacity-75 mr-1">
                                            [{colLet}]
                                          </span>
                                          {sheetHeaders[i] || `Lajur ${colLet}`}
                                        </th>
                                      );
                                    }
                                  )}
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-100">
                                {paginatedSheetRows.length === 0 ? (
                                  <tr>
                                    <td
                                      colSpan={
                                        Math.max(
                                          sheetHeaders.length,
                                          syncMode === 'crosscheck' ? targetColIndex + 1 : 0
                                        ) + 1
                                      }
                                      className="px-6 py-10 text-center text-slate-500"
                                    >
                                      Tiada baris rekod sepadan dengan penapis ini.
                                    </td>
                                  </tr>
                                ) : (
                                  paginatedSheetRows.map(({ row, rowNumber }) => (
                                    <tr key={rowNumber} className="hover:bg-slate-50/60">
                                      <td className="px-3 py-2 text-center font-mono text-slate-400 tabular-nums">
                                        {rowNumber}
                                      </td>
                                      {Array.from(
                                        {
                                          length: Math.max(
                                            sheetHeaders.length,
                                            syncMode === 'crosscheck' ? targetColIndex + 1 : 0
                                          ),
                                        },
                                        (_, cIdx) => {
                                          const isTarget =
                                            syncMode === 'crosscheck' && cIdx === targetColIndex;
                                          const isMatch =
                                            syncMode === 'crosscheck' && cIdx === matchColIndex;
                                          const cellVal = row[cIdx] ?? '';
                                          return (
                                            <td
                                              key={cIdx}
                                              className={`max-w-[260px] truncate px-3 py-2 ${
                                                isTarget
                                                  ? 'bg-emerald-50/40 font-mono font-medium text-emerald-900'
                                                  : isMatch
                                                  ? 'bg-amber-50/40 font-medium text-slate-900'
                                                  : 'text-slate-800'
                                              }`}
                                              title={cellVal}
                                            >
                                              {cellVal}
                                            </td>
                                          );
                                        }
                                      )}
                                    </tr>
                                  ))
                                )}
                              </tbody>
                            </table>
                          </div>

                          {displayedSheetRows.length > SHEET_PAGE_SIZE && (
                            <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 bg-slate-50 px-6 py-3 text-xs text-slate-600">
                              <span className="tabular-nums">
                                Menunjukkan baris{' '}
                                {(safeSheetPage - 1) * SHEET_PAGE_SIZE + 1}–
                                {Math.min(
                                  safeSheetPage * SHEET_PAGE_SIZE,
                                  displayedSheetRows.length
                                )}{' '}
                                daripada {displayedSheetRows.length} baris
                              </span>
                              <div className="flex items-center gap-2">
                                <button
                                  type="button"
                                  onClick={() => setSheetPage((p) => Math.max(1, p - 1))}
                                  disabled={safeSheetPage <= 1}
                                  className="h-8 rounded-md border border-slate-200 bg-white px-3 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50"
                                >
                                  Sebelumnya
                                </button>
                                <span className="font-mono tabular-nums">
                                  {safeSheetPage} / {totalSheetPages}
                                </span>
                                <button
                                  type="button"
                                  onClick={() =>
                                    setSheetPage((p) => Math.min(totalSheetPages, p + 1))
                                  }
                                  disabled={safeSheetPage >= totalSheetPages}
                                  className="h-8 rounded-md border border-slate-200 bg-white px-3 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50"
                                >
                                  Seterusnya
                                </button>
                              </div>
                            </div>
                          )}
                        </>
                      )}
                    </>
                  )}
                </div>
              )}

              {/* SECTION 4: COLUMN SETTINGS */}
              {activeSection === 'columns' && (
                <div className="space-y-6">
                  {syncMode === 'crosscheck' && (
                    <div className="rounded-xl border border-slate-200 bg-white p-6">
                      <h2 className="text-base font-semibold text-slate-900">
                        Tetapan Semakan Silang (Lajur {matchColumnLetter} → Lajur{' '}
                        {targetColumnLetter})
                      </h2>
                      <p className="mt-1 text-xs text-slate-500">
                        Konfigurasikan lajur rujukan, lajur sasaran ID Hakmilik Baru, serta arahan
                        tambahan untuk pembacaan dokumen PDF.
                      </p>

                      <div className="mt-5 grid grid-cols-1 gap-4 sm:grid-cols-2">
                        <div>
                          <label className="mb-1.5 block text-xs font-medium text-slate-700">
                            Huruf Lajur ID Hakmilik di Sheet (Padanan ID Lama PDF)
                          </label>
                          <input
                            type="text"
                            value={matchColumnLetter}
                            onChange={(e) =>
                              setMatchColumnLetter(sanitizeColumnLetter(e.target.value, 'D'))
                            }
                            maxLength={3}
                            className="h-10 w-full rounded-lg border border-slate-200 px-3 font-mono text-sm uppercase text-slate-900 focus:border-emerald-700 focus:outline-none"
                          />
                          <p className="mt-1 text-xs text-slate-500">
                            Tajuk semasa dalam Sheet: {matchColumnHeaderName}
                          </p>
                        </div>

                        <div>
                          <label className="mb-1.5 block text-xs font-medium text-slate-700">
                            Huruf Lajur Sasaran Kemaskini (ID Hakmilik Baru)
                          </label>
                          <input
                            type="text"
                            value={targetColumnLetter}
                            onChange={(e) =>
                              setTargetColumnLetter(sanitizeColumnLetter(e.target.value, 'U'))
                            }
                            maxLength={3}
                            className="h-10 w-full rounded-lg border border-slate-200 px-3 font-mono text-sm uppercase text-slate-900 focus:border-emerald-700 focus:outline-none"
                          />
                          <p className="mt-1 text-xs text-slate-500">
                            Tajuk semasa dalam Sheet: {targetColumnHeaderName}
                          </p>
                        </div>
                      </div>

                      <div className="mt-5">
                        <label className="mb-1.5 block text-xs font-medium text-slate-700">
                          Arahan Tambahan Pengekstrakan PDF (Pilihan)
                        </label>
                        <textarea
                          value={customInstructions}
                          onChange={(e) => setCustomInstructions(e.target.value)}
                          rows={3}
                          placeholder="Contoh: ID Hakmilik Lama berada di bahagian 'Hakmilik Terdahulu / Bekas Hakmilik' dan ID Hakmilik Baru di bahagian atas kanan geran."
                          className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
                        />
                      </div>
                    </div>
                  )}

                  {syncMode === 'append' && (
                    <ColumnConfigPanel
                      columns={columns}
                      sheetHeaders={sheetHeaders}
                      customInstructions={customInstructions}
                      onChangeColumns={setColumns}
                      onChangeCustomInstructions={setCustomInstructions}
                    />
                  )}
                </div>
              )}
            </div>
          </div>
        </main>
      )}

      {/* Modals */}
      {token && (
        <>
          <DriveFolderPickerModal
            isOpen={isFolderModalOpen}
            token={token}
            onClose={() => setIsFolderModalOpen(false)}
            onSelectFolder={(folder) => void handleSelectFolder(folder)}
            onAuthError={handleAuthExpired}
          />
          <SheetPickerModal
            isOpen={isSheetModalOpen}
            token={token}
            currentColumns={columns}
            onClose={() => setIsSheetModalOpen(false)}
            onSelectSpreadsheet={(meta) => void handleSelectSpreadsheet(meta)}
            onAuthError={handleAuthExpired}
          />
        </>
      )}

      <ConfirmSheetWriteModal
        isOpen={isConfirmWriteOpen}
        mode={syncMode}
        spreadsheetTitle={spreadsheet?.title ?? ''}
        sheetTabName={selectedTab}
        rowsToWrite={unsyncedAppendRows}
        willWriteHeaders={sheetHeaders.length === 0}
        columnNames={displayHeaders}
        matchColumnLetter={matchColumnLetter}
        targetColumnLetter={targetColumnLetter}
        targetColumnHeader={targetColumnHeaderName}
        cellUpdates={readyCrossCheckUpdates}
        isSubmitting={isWritingSheet}
        onCancel={() => setIsConfirmWriteOpen(false)}
        onConfirm={() => void handleConfirmWriteToSheet()}
      />
    </div>
  );
}
