import React, { useEffect, useState } from 'react';
import { FileSpreadsheet, Search, X, Loader2, Link2, Plus } from 'lucide-react';
import type { ColumnDefinition, SpreadsheetMetadata, SpreadsheetSummary } from '../types';
import {
  createSpreadsheet,
  extractDriveIdFromInput,
  getSpreadsheetMetadata,
  listSpreadsheets,
} from '../lib/googleApi';
import { COLUMN_PRESETS } from '../data/presets';

interface SheetPickerModalProps {
  isOpen: boolean;
  token: string;
  currentColumns: ColumnDefinition[];
  onClose: () => void;
  onSelectSpreadsheet: (metadata: SpreadsheetMetadata) => void;
  onAuthError: () => void;
}

export const SheetPickerModal: React.FC<SheetPickerModalProps> = ({
  isOpen,
  token,
  currentColumns,
  onClose,
  onSelectSpreadsheet,
  onAuthError,
}) => {
  const [mode, setMode] = useState<'existing' | 'create'>('existing');
  const [sheets, setSheets] = useState<SpreadsheetSummary[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [directInput, setDirectInput] = useState('');
  const [newTitle, setNewTitle] = useState('Rekod Hakmilik KPPU');
  const [newTabName, setNewTabName] = useState('Data PDF');
  const [selectedPresetId, setSelectedPresetId] = useState<string>('current');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const loadSheets = async (query?: string) => {
    setLoading(true);
    setError(null);
    try {
      const list = await listSpreadsheets(token, query);
      setSheets(list);
    } catch (err: unknown) {
      if (err instanceof Error && err.name === 'GoogleAuthExpiredError') {
        onAuthError();
        return;
      }
      setError(err instanceof Error ? err.message : 'Gagal memuatkan senarai Google Sheets.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (!isOpen) return;
    setMode('existing');
    setSearchQuery('');
    setDirectInput('');
    setError(null);
    void loadSheets();
  }, [isOpen]);

  if (!isOpen) return null;

  const handleChooseSheet = async (spreadsheetId: string) => {
    setLoading(true);
    setError(null);
    try {
      const meta = await getSpreadsheetMetadata(token, spreadsheetId);
      onSelectSpreadsheet(meta);
      onClose();
    } catch (err: unknown) {
      if (err instanceof Error && err.name === 'GoogleAuthExpiredError') {
        onAuthError();
        return;
      }
      setError(err instanceof Error ? err.message : 'Gagal membuka Google Sheet tersebut.');
    } finally {
      setLoading(false);
    }
  };

  const handleDirectResolve = async (e: React.FormEvent) => {
    e.preventDefault();
    const id = extractDriveIdFromInput(directInput);
    if (!id) {
      setError('Sila masukkan pautan atau ID Google Sheet yang sah.');
      return;
    }
    await handleChooseSheet(id);
  };

  const handleCreateNewSheet = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newTitle.trim() || !newTabName.trim()) {
      setError('Nama fail dan nama tab Google Sheet diperlukan.');
      return;
    }

    let headers: string[];
    if (selectedPresetId === 'current') {
      headers = currentColumns.map((c) => c.name);
    } else {
      const preset = COLUMN_PRESETS.find((p) => p.id === selectedPresetId);
      headers = preset ? preset.columns.map((c) => c.name) : currentColumns.map((c) => c.name);
    }

    setLoading(true);
    setError(null);
    try {
      const created = await createSpreadsheet(
        token,
        newTitle.trim(),
        newTabName.trim(),
        headers
      );
      onSelectSpreadsheet(created);
      onClose();
    } catch (err: unknown) {
      if (err instanceof Error && err.name === 'GoogleAuthExpiredError') {
        onAuthError();
        return;
      }
      setError(err instanceof Error ? err.message : 'Gagal mencipta Google Sheet baharu.');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="sheet-picker-title"
    >
      <div className="w-full max-w-2xl rounded-xl border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 id="sheet-picker-title" className="text-base font-semibold text-slate-900">
              Pilih atau Cipta Google Sheet
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Pilih fail hamparan sedia ada atau bina fail baharu dengan lajur sedia guna.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-2 text-slate-500 hover:bg-slate-100 hover:text-slate-900"
            aria-label="Tutup tetingkap"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="border-b border-slate-200 px-6 py-3">
          <div className="inline-flex rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => {
                setMode('existing');
                setError(null);
              }}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                mode === 'existing'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Pilih Sheet Sedia Ada
            </button>
            <button
              type="button"
              onClick={() => {
                setMode('create');
                setError(null);
              }}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                mode === 'create'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Cipta Google Sheet Baharu
            </button>
          </div>
        </div>

        <div className="space-y-4 p-6">
          {error && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-sm text-red-700">
              {error}
            </div>
          )}

          {mode === 'existing' ? (
            <>
              <form onSubmit={handleDirectResolve} className="flex flex-col gap-2 sm:flex-row">
                <div className="relative flex-1">
                  <Link2 className="pointer-events-none absolute top-1/2 left-3 h-4 w-4 -translate-y-1/2 text-slate-400" />
                  <input
                    type="text"
                    value={directInput}
                    onChange={(e) => setDirectInput(e.target.value)}
                    placeholder="Tampal URL atau ID Google Sheet..."
                    className="h-10 w-full rounded-lg border border-slate-200 bg-slate-50 pr-3 pl-9 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:bg-white focus:outline-none"
                  />
                </div>
                <button
                  type="submit"
                  disabled={!directInput.trim() || loading}
                  className="h-10 shrink-0 rounded-lg border border-slate-200 bg-white px-4 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
                >
                  Buka Pautan
                </button>
              </form>

              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  void loadSheets(searchQuery);
                }}
                className="flex gap-2"
              >
                <div className="relative flex-1">
                  <Search className="pointer-events-none absolute top-1/2 left-3 h-4 w-4 -translate-y-1/2 text-slate-400" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Cari nama Google Sheet..."
                    className="h-10 w-full rounded-lg border border-slate-200 bg-white pr-3 pl-9 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
                  />
                </div>
                <button
                  type="submit"
                  disabled={loading}
                  className="h-10 shrink-0 rounded-lg bg-slate-900 px-4 text-sm font-medium text-white hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap"
                >
                  Cari
                </button>
              </form>

              <div className="max-h-72 divide-y divide-slate-100 overflow-y-auto rounded-lg border border-slate-200">
                {loading ? (
                  <div className="flex items-center justify-center gap-2 py-12 text-sm text-slate-500">
                    <Loader2 className="h-4 w-4 animate-spin text-emerald-700" />
                    <span>Memuatkan senarai Google Sheets...</span>
                  </div>
                ) : sheets.length === 0 ? (
                  <div className="py-12 text-center text-sm text-slate-500">
                    Tiada Google Sheet ditemui.
                  </div>
                ) : (
                  sheets.map((sheet) => (
                    <div
                      key={sheet.id}
                      className="flex items-center justify-between gap-3 px-4 py-3 hover:bg-slate-50"
                    >
                      <div className="flex min-w-0 items-center gap-2.5">
                        <FileSpreadsheet className="h-4 w-4 shrink-0 text-emerald-700" />
                        <div className="min-w-0">
                          <div className="truncate text-sm font-medium text-slate-800">
                            {sheet.name}
                          </div>
                          {sheet.modifiedTime && (
                            <div className="text-xs text-slate-500 tabular-nums">
                              Dikemaskini:{' '}
                              {new Date(sheet.modifiedTime).toLocaleDateString('ms-MY', {
                                day: '2-digit',
                                month: 'short',
                                year: 'numeric',
                              })}
                            </div>
                          )}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => void handleChooseSheet(sheet.id)}
                        className="shrink-0 rounded-md bg-emerald-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-emerald-800 whitespace-nowrap"
                      >
                        Pilih Sheet
                      </button>
                    </div>
                  ))
                )}
              </div>
            </>
          ) : (
            <form onSubmit={handleCreateNewSheet} className="space-y-4">
              <div>
                <label className="mb-1.5 block text-xs font-medium text-slate-700">
                  Nama Fail Google Sheet Baharu
                </label>
                <input
                  type="text"
                  value={newTitle}
                  onChange={(e) => setNewTitle(e.target.value)}
                  className="h-10 w-full rounded-lg border border-slate-200 px-3 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none"
                  required
                />
              </div>

              <div>
                <label className="mb-1.5 block text-xs font-medium text-slate-700">
                  Nama Tab Pertama
                </label>
                <input
                  type="text"
                  value={newTabName}
                  onChange={(e) => setNewTabName(e.target.value)}
                  className="h-10 w-full rounded-lg border border-slate-200 px-3 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none"
                  required
                />
              </div>

              <div>
                <label className="mb-1.5 block text-xs font-medium text-slate-700">
                  Templat Lajur Permulaan
                </label>
                <select
                  value={selectedPresetId}
                  onChange={(e) => setSelectedPresetId(e.target.value)}
                  className="h-10 w-full rounded-lg border border-slate-200 bg-white px-3 text-sm text-slate-900 focus:border-emerald-700 focus:outline-none"
                >
                  <option value="current">
                    Guna tetapan lajur semasa ({currentColumns.length} lajur)
                  </option>
                  {COLUMN_PRESETS.map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.label} ({p.columns.length} lajur)
                    </option>
                  ))}
                </select>
              </div>

              <div className="flex justify-end pt-2">
                <button
                  type="submit"
                  disabled={loading}
                  className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-4 text-sm font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
                >
                  {loading ? (
                    <Loader2 className="h-4 w-4 animate-spin" />
                  ) : (
                    <Plus className="h-4 w-4" />
                  )}
                  <span>Cipta & Pilih Sheet Ini</span>
                </button>
              </div>
            </form>
          )}
        </div>

        <div className="flex justify-end border-t border-slate-200 bg-slate-50 px-6 py-3 rounded-b-xl">
          <button
            type="button"
            onClick={onClose}
            className="h-9 rounded-lg border border-slate-200 bg-white px-4 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
          >
            Tutup
          </button>
        </div>
      </div>
    </div>
  );
};
