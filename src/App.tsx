import React, { useCallback, useEffect, useMemo, useState } from 'react';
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
  Plus,
  RefreshCw,
  Search,
  Sparkles,
  Table2,
  Trash2,
  AlertCircle,
  SlidersHorizontal,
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
  extractDriveIdFromInput,
  extractPdfViaServer,
  getDriveFolderMetadata,
  getSpreadsheetMetadata,
  GoogleAuthExpiredError,
  listFolderPdfs,
  readSheetValues,
  writeSheetHeaders,
} from './lib/googleApi';
import {
  COLUMN_PRESETS,
  createColumnsFromHeaders,
  createColumnsFromPreset,
} from './data/presets';
import type {
  ColumnDefinition,
  DriveFolder,
  DrivePdfFile,
  ExtractedRow,
  ExtractionStatus,
  SpreadsheetMetadata,
} from './types';
import { GoogleSignInButton } from './components/GoogleSignInButton';
import { DriveFolderPickerModal } from './components/DriveFolderPickerModal';
import { SheetPickerModal } from './components/SheetPickerModal';
import { ConfirmSheetWriteModal } from './components/ConfirmSheetWriteModal';
import { ColumnConfigPanel } from './components/ColumnConfigPanel';

type WorkspaceSection = 'setup' | 'pdfs' | 'preview' | 'columns';
type PdfFilter = 'all' | 'pending' | 'extracted' | 'in_sheet';

const PREFS_STORAGE_KEY = 'kppu_pdf_sheets_prefs_v1';

interface SavedPrefs {
  folder?: DriveFolder | null;
  spreadsheetId?: string | null;
  sheetTab?: string | null;
  columns?: ColumnDefinition[];
  customInstructions?: string;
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

export default function App() {
  const initialPrefs = useMemo(() => loadSavedPrefs(), []);

  const [needsAuth, setNeedsAuth] = useState(true);
  const [authChecking, setAuthChecking] = useState(true);
  const [isLoggingIn, setIsLoggingIn] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [token, setToken] = useState<string | null>(null);
  const [authError, setAuthError] = useState<string | null>(null);

  const [activeSection, setActiveSection] = useState<WorkspaceSection>('setup');

  // Drive source state
  const [selectedFolder, setSelectedFolder] = useState<DriveFolder | null>(
    initialPrefs.folder ?? null
  );
  const [folderUrlInput, setFolderUrlInput] = useState('');
  const [pdfs, setPdfs] = useState<DrivePdfFile[]>([]);
  const [loadingPdfs, setLoadingPdfs] = useState(false);
  const [selectedPdfIds, setSelectedPdfIds] = useState<Record<string, boolean>>({});
  const [pdfSearch, setPdfSearch] = useState('');
  const [pdfFilter, setPdfFilter] = useState<PdfFilter>('all');

  // Sheet target state
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetMetadata | null>(null);
  const [selectedTab, setSelectedTab] = useState<string>(initialPrefs.sheetTab ?? '');
  const [sheetUrlInput, setSheetUrlInput] = useState('');
  const [sheetHeaders, setSheetHeaders] = useState<string[]>([]);
  const [sheetRows, setSheetRows] = useState<string[][]>([]);
  const [loadingSheet, setLoadingSheet] = useState(false);

  // Column schema & instructions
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
  const [extractedRows, setExtractedRows] = useState<ExtractedRow[]>([]);
  const [batchProgress, setBatchProgress] = useState<{
    current: number;
    total: number;
    currentFileName: string;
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

  // Persist non-sensitive workspace preferences
  useEffect(() => {
    try {
      const prefs: SavedPrefs = {
        folder: selectedFolder,
        spreadsheetId: spreadsheet?.spreadsheetId ?? initialPrefs.spreadsheetId ?? null,
        sheetTab: selectedTab || null,
        columns,
        customInstructions,
      };
      localStorage.setItem(PREFS_STORAGE_KEY, JSON.stringify(prefs));
    } catch {
      // Ignore storage quota errors
    }
  }, [selectedFolder, spreadsheet, selectedTab, columns, customInstructions, initialPrefs.spreadsheetId]);

  const handleAuthExpired = useCallback(() => {
    clearAccessToken();
    setToken(null);
    setNeedsAuth(true);
    setAuthError('Sesi Google telah tamat tempoh. Sila log masuk semula untuk meneruskan.');
  }, []);

  // Auth listener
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
    async (spreadsheetId: string, tabName: string, activeToken: string, syncHeadersIfPresent = false) => {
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

  // Restore saved folder and spreadsheet metadata after login
  useEffect(() => {
    if (!token) return;
    if (selectedFolder?.id) {
      void refreshPdfs(selectedFolder.id, token);
    }
    const targetSpreadsheetId = spreadsheet?.spreadsheetId ?? initialPrefs.spreadsheetId;
    if (targetSpreadsheetId && !spreadsheet) {
      void (async () => {
        try {
          const meta = await getSpreadsheetMetadata(token, targetSpreadsheetId);
          setSpreadsheet(meta);
          const tab =
            meta.sheets.find((s) => s.title === initialPrefs.sheetTab)?.title ??
            meta.sheets[0]?.title ??
            '';
          setSelectedTab(tab);
          if (tab) {
            await refreshSheetTabData(meta.spreadsheetId, tab, token, false);
          }
        } catch {
          // Saved spreadsheet might no longer be accessible; ignore quietly
        }
      })();
    }
  }, [token]);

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
    const defaultTab = meta.sheets[0]?.title ?? '';
    setSelectedTab(defaultTab);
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
    if (token && spreadsheet) {
      await refreshSheetTabData(spreadsheet.spreadsheetId, newTab, token, true);
    }
  };

  // Duplicate detection against existing Google Sheet rows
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

  const isPdfInSheet = useCallback(
    (pdf: DrivePdfFile) =>
      existingFileIds.has(pdf.id) || existingFileNames.has(pdf.name.trim().toLowerCase()),
    [existingFileIds, existingFileNames]
  );

  const filteredPdfs = useMemo(() => {
    return pdfs.filter((pdf) => {
      if (pdfSearch.trim()) {
        const q = pdfSearch.trim().toLowerCase();
        if (!pdf.name.toLowerCase().includes(q)) return false;
      }
      const inSheet = isPdfInSheet(pdf);
      const status = extractionStatusMap[pdf.id]?.state ?? 'idle';
      if (pdfFilter === 'in_sheet') return inSheet;
      if (pdfFilter === 'extracted') return status === 'done';
      if (pdfFilter === 'pending') return !inSheet && status !== 'done';
      return true;
    });
  }, [pdfs, pdfSearch, pdfFilter, isPdfInSheet, extractionStatusMap]);

  const selectedPdfList = useMemo(
    () => pdfs.filter((p) => selectedPdfIds[p.id]),
    [pdfs, selectedPdfIds]
  );

  const unsyncedRows = useMemo(
    () => extractedRows.filter((r) => !r.synced),
    [extractedRows]
  );

  const extractFiles = async (targetFiles: DrivePdfFile[]) => {
    const activeToken = getAccessToken() || token;
    if (!activeToken) {
      handleAuthExpired();
      return;
    }
    if (targetFiles.length === 0) return;

    setBanner(null);
    let successCount = 0;
    let errorCount = 0;

    for (let i = 0; i < targetFiles.length; i++) {
      const file = targetFiles[i];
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
        const result = await extractPdfViaServer(activeToken, {
          fileId: file.id,
          fileName: file.name,
          columns,
          customInstructions,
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
        successCount++;
      } catch (err: unknown) {
        if (err instanceof GoogleAuthExpiredError) {
          setBatchProgress(null);
          handleAuthExpired();
          return;
        }
        errorCount++;
        setExtractionStatusMap((prev) => ({
          ...prev,
          [file.id]: {
            state: 'error',
            message: err instanceof Error ? err.message : 'Gagal mengekstrak PDF.',
          },
        }));
      }
    }

    setBatchProgress(null);
    setSelectedPdfIds({});

    if (successCount > 0 && errorCount === 0) {
      setBanner({
        type: 'success',
        text: `${successCount} dokumen PDF berjaya diekstrak. Semak data di jadual pratonton sebelum mengemas kini Google Sheet.`,
      });
      setActiveSection('preview');
      setPreviewMode('new');
    } else if (successCount > 0) {
      setBanner({
        type: 'info',
        text: `${successCount} dokumen berjaya diekstrak, ${errorCount} gagal. Sila semak butiran ralat pada senarai PDF.`,
      });
    } else if (errorCount > 0) {
      setBanner({
        type: 'error',
        text: `Pengekstrakan gagal bagi ${errorCount} dokumen. Sila semak mesej ralat pada baris fail.`,
      });
    }
  };

  const handleSelectAllPending = () => {
    const next: Record<string, boolean> = {};
    for (const pdf of filteredPdfs) {
      if (!isPdfInSheet(pdf)) {
        next[pdf.id] = true;
      }
    }
    setSelectedPdfIds(next);
  };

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
    if (!activeToken || !spreadsheet || !selectedTab || unsyncedRows.length === 0) return;

    setIsWritingSheet(true);
    try {
      // Determine exact target column order:
      // If Sheet already has headers, align strictly with Sheet headers; otherwise write columns as headers.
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

      const matrix = unsyncedRows.map((row) =>
        targetHeaders.map((header) => row.values[header] ?? '')
      );

      const { updatedRows } = await appendSheetRows(
        activeToken,
        spreadsheet.spreadsheetId,
        selectedTab,
        matrix
      );

      const syncedKeys = new Set(unsyncedRows.map((r) => r.rowKey));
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
    } catch (err: unknown) {
      if (err instanceof GoogleAuthExpiredError) {
        setIsConfirmWriteOpen(false);
        handleAuthExpired();
        return;
      }
      setBanner({
        type: 'error',
        text: err instanceof Error ? err.message : 'Gagal mengemas kini Google Sheet.',
      });
      setIsConfirmWriteOpen(false);
    } finally {
      setIsWritingSheet(false);
    }
  };

  const handleExportCsv = () => {
    if (unsyncedRows.length === 0) return;
    const headers = columns.map((c) => c.name);
    const escapeCsv = (val: string) => {
      const s = String(val ?? '');
      if (s.includes('"') || s.includes(',') || s.includes('\n')) {
        return `"${s.replace(/"/g, '""')}"`;
      }
      return s;
    };
    const csvLines = [
      headers.map(escapeCsv).join(','),
      ...unsyncedRows.map((row) => headers.map((h) => escapeCsv(row.values[h] ?? '')).join(',')),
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
                Pratonton Data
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
              Aliran Kerja Google Drive ke Google Sheets
            </p>
            <h1 className="mt-2 max-w-2xl text-2xl font-bold tracking-tight text-slate-900 sm:text-3xl [text-wrap:balance]">
              Ekstrak maklumat dokumen PDF daripada Google Drive terus ke Google Sheets
            </h1>
            <p className="mt-3 max-w-2xl text-sm leading-relaxed text-slate-600">
              Sambungkan akaun Google anda untuk memilih folder sumber PDF, membaca medan penting
              secara berstruktur termasuk dokumen imbasan, menyemak jadual pratonton, dan
              mengemas kini rekod baharu tanpa duplikasi.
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
                  Pilih folder PDF dalam Google Drive serta fail dan tab Google Sheet sasaran anda.
                </p>
              </div>
              <div>
                <div className="text-xs font-semibold text-slate-900">
                  02. Ekstrak Medan PDF
                </div>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Pilih dokumen yang belum direkodkan dan ekstrak medan mengikut lajur hamparan.
                </p>
              </div>
              <div>
                <div className="text-xs font-semibold text-slate-900">
                  03. Semak & Kemas Kini
                </div>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Sunting sebarang nilai dalam jadual pratonton dan sahkan sebelum baris ditulis.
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
                {selectedFolder ? `${pdfs.length} dokumen PDF ditemui` : 'Pilih folder PDF'}
              </div>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white px-5 py-4">
              <div className="text-xs text-slate-500">Google Sheet Sasaran</div>
              <div className="mt-1 truncate text-sm font-semibold text-slate-900">
                {spreadsheet ? spreadsheet.title : 'Belum dipilih'}
              </div>
              <div className="mt-0.5 truncate text-xs text-slate-500 tabular-nums">
                {spreadsheet && selectedTab
                  ? `Tab: ${selectedTab} · ${sheetRows.length} baris`
                  : 'Pilih atau cipta Sheet'}
              </div>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white px-5 py-4">
              <div className="text-xs text-slate-500">Pratonton Kemas Kini</div>
              <div className="mt-1 font-mono text-sm font-semibold text-emerald-700 tabular-nums">
                {unsyncedRows.length} baris baharu
              </div>
              <div className="mt-0.5 text-xs text-slate-500 tabular-nums">
                {columns.length} lajur dikonfigurasi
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
                ['pdfs', `02. PDF (${pdfs.length})`],
                ['preview', `03. Pratonton (${unsyncedRows.length})`],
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
                  <span className="font-mono text-xs opacity-80 tabular-nums">{pdfs.length}</span>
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
                    <span>03. Pratonton & Sheet</span>
                  </span>
                  <span className="font-mono text-xs opacity-80 tabular-nums">
                    {unsyncedRows.length}
                  </span>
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
                    {columns.length}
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
                              Pilih folder yang menyimpan fail-fail dokumen PDF untuk diekstrak.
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
                              Pilih hamparan dan tab yang akan dikemaskini dengan data PDF.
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
                                      ? `${sheetHeaders.length} lajur tajuk · ${sheetRows.length} baris sedia ada`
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
                              Tiada Google Sheet dipilih lagi. Anda boleh memilih hamparan sedia
                              ada atau mencipta hamparan baharu.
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
                        Langkah Seterusnya: Semak Dokumen PDF & Lajur
                      </h3>
                      <p className="mt-0.5 text-xs text-slate-500">
                        {selectedFolder && spreadsheet
                          ? `Folder "${selectedFolder.name}" dan Sheet "${spreadsheet.title}" sedia digunakan.`
                          : 'Pilih kedua-dua folder Google Drive dan Google Sheet sasaran untuk mula mengekstrak PDF.'}
                      </p>
                    </div>
                    <div className="flex shrink-0 items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setActiveSection('columns')}
                        className="h-10 rounded-lg border border-slate-200 bg-white px-4 text-sm font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                      >
                        Semak Lajur ({columns.length})
                      </button>
                      <button
                        type="button"
                        onClick={() => setActiveSection('pdfs')}
                        disabled={!selectedFolder}
                        className="h-10 rounded-lg bg-emerald-700 px-4 text-sm font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                      >
                        Lihat Senarai PDF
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
                        Tandakan dokumen yang ingin dibaca dan klik &ldquo;Ekstrak Data PDF&rdquo;.
                        Fail yang sudah direkodkan dalam Sheet ditanda secara automatik.
                      </p>
                    </div>
                    <div className="flex flex-wrap items-center gap-2 shrink-0">
                      <button
                        type="button"
                        onClick={handleSelectAllPending}
                        disabled={pdfs.length === 0 || Boolean(batchProgress)}
                        className="h-9 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                      >
                        Pilih Belum Diproses
                      </button>
                      <button
                        type="button"
                        onClick={() => void extractFiles(selectedPdfList)}
                        disabled={selectedPdfList.length === 0 || Boolean(batchProgress)}
                        className="inline-flex h-9 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                      >
                        {batchProgress ? (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        ) : (
                          <Sparkles className="h-3.5 w-3.5" />
                        )}
                        <span>
                          Ekstrak Data PDF ({selectedPdfList.length})
                        </span>
                      </button>
                    </div>
                  </div>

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
                          ['all', 'Semua'],
                          ['pending', 'Belum Diproses'],
                          ['extracted', 'Diekstrak'],
                          ['in_sheet', 'Dalam Sheet'],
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
                    <div className="flex items-center justify-between gap-4 border-b border-emerald-200 bg-emerald-50 px-6 py-3 text-xs text-emerald-900">
                      <div className="flex items-center gap-2.5 min-w-0">
                        <Loader2 className="h-4 w-4 shrink-0 animate-spin text-emerald-700" />
                        <span className="truncate font-medium">
                          Memproses fail {batchProgress.current} daripada {batchProgress.total}:{' '}
                          {batchProgress.currentFileName}
                        </span>
                      </div>
                      <span className="font-mono font-semibold tabular-nums shrink-0">
                        {Math.round((batchProgress.current / batchProgress.total) * 100)}%
                      </span>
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
                      {pdfs.length === 0
                        ? 'Tiada dokumen PDF ditemui dalam folder ini.'
                        : 'Tiada dokumen PDF sepadan dengan carian atau penapis semasa.'}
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
                            <th className="w-32 px-4 py-2.5 text-right">Tindakan</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {filteredPdfs.map((pdf) => {
                            const inSheet = isPdfInSheet(pdf);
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
                                    <div className="mt-0.5 text-xs text-red-700">
                                      {exStatus.message}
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
                                  ) : exStatus?.state === 'done' ? (
                                    <span className="inline-flex items-center gap-1.5 font-medium text-emerald-700">
                                      <CheckCircle2 className="h-3.5 w-3.5" />
                                      <span>Sedia di Pratonton</span>
                                    </span>
                                  ) : inSheet ? (
                                    <span className="inline-flex items-center gap-1.5 font-medium text-slate-700">
                                      <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700" />
                                      <span>Sudah di Sheet</span>
                                    </span>
                                  ) : (
                                    <span className="text-slate-500">Belum Diproses</span>
                                  )}
                                </td>
                                <td className="px-4 py-2.5 text-right">
                                  <button
                                    type="button"
                                    onClick={() => void extractFiles([pdf])}
                                    disabled={Boolean(batchProgress)}
                                    className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                                  >
                                    {exStatus?.state === 'done' ? 'Ekstrak Semula' : 'Ekstrak'}
                                  </button>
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
                        Pratonton Data & Rekod Google Sheet
                      </h2>
                      <p className="mt-1 text-xs text-slate-500">
                        Sunting sebarang sel secara terus sebelum menekan butang kemas kini ke
                        Google Sheet.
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
                          Data Baharu ({unsyncedRows.length})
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
                            disabled={unsyncedRows.length === 0}
                            className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                          >
                            <Download className="h-3.5 w-3.5" />
                            <span>CSV</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => setIsConfirmWriteOpen(true)}
                            disabled={unsyncedRows.length === 0 || !spreadsheet || !selectedTab}
                            className="inline-flex h-9 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                          >
                            <FileSpreadsheet className="h-3.5 w-3.5" />
                            <span>Kemas Kini Google Sheet ({unsyncedRows.length})</span>
                          </button>
                        </>
                      )}
                    </div>
                  </div>

                  {previewMode === 'new' ? (
                    <>
                      {!spreadsheet && (
                        <div className="border-b border-amber-200 bg-amber-50 px-6 py-3 text-xs text-amber-800">
                          Google Sheet sasaran belum dipilih. Pilih atau cipta Sheet di bahagian
                          &ldquo;Sumber & Sasaran&rdquo; sebelum mengemas kini data.
                        </div>
                      )}

                      {unsyncedRows.length === 0 ? (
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
                                {unsyncedRows.map((row, idx) => (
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
                  ) : (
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
                          Tab &ldquo;{selectedTab}&rdquo; masih kosong. Apabila anda mengemas kini
                          baris baharu, tajuk lajur akan ditulis secara automatik.
                        </div>
                      ) : (
                        <div className="overflow-x-auto">
                          <table className="w-full min-w-[800px] border-collapse text-left text-xs">
                            <thead>
                              <tr className="border-b border-slate-200 bg-slate-50 font-medium text-slate-600">
                                <th className="w-12 px-3 py-2.5 text-center">#</th>
                                {sheetHeaders.map((h, i) => (
                                  <th key={`${h}_${i}`} className="min-w-[130px] px-3 py-2.5">
                                    {h || `Lajur ${i + 1}`}
                                  </th>
                                ))}
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-100">
                              {sheetRows.length === 0 ? (
                                <tr>
                                  <td
                                    colSpan={sheetHeaders.length + 1}
                                    className="px-6 py-10 text-center text-slate-500"
                                  >
                                    Tiada baris rekod di bawah tajuk lajur lagi.
                                  </td>
                                </tr>
                              ) : (
                                sheetRows.map((row, rIdx) => (
                                  <tr key={rIdx} className="hover:bg-slate-50/60">
                                    <td className="px-3 py-2 text-center font-mono text-slate-400 tabular-nums">
                                      {rIdx + 1}
                                    </td>
                                    {sheetHeaders.map((_, cIdx) => (
                                      <td
                                        key={cIdx}
                                        className="max-w-[260px] truncate px-3 py-2 text-slate-800"
                                        title={row[cIdx] ?? ''}
                                      >
                                        {row[cIdx] ?? ''}
                                      </td>
                                    ))}
                                  </tr>
                                ))
                              )}
                            </tbody>
                          </table>
                        </div>
                      )}
                    </>
                  )}
                </div>
              )}

              {/* SECTION 4: COLUMN SETTINGS */}
              {activeSection === 'columns' && (
                <ColumnConfigPanel
                  columns={columns}
                  sheetHeaders={sheetHeaders}
                  customInstructions={customInstructions}
                  onChangeColumns={setColumns}
                  onChangeCustomInstructions={setCustomInstructions}
                />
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
        spreadsheetTitle={spreadsheet?.title ?? ''}
        sheetTabName={selectedTab}
        rowsToWrite={unsyncedRows}
        willWriteHeaders={sheetHeaders.length === 0}
        columnNames={displayHeaders}
        isSubmitting={isWritingSheet}
        onCancel={() => setIsConfirmWriteOpen(false)}
        onConfirm={() => void handleConfirmWriteToSheet()}
      />
    </div>
  );
}
