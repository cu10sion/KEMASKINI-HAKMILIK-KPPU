import React, { useEffect, useState } from 'react';
import { Folder, ChevronRight, Search, X, ArrowLeft, Loader2, Link2 } from 'lucide-react';
import type { DriveFolder } from '../types';
import {
  extractDriveIdFromInput,
  getDriveFolderMetadata,
  listDriveFolders,
} from '../lib/googleApi';

interface DriveFolderPickerModalProps {
  isOpen: boolean;
  token: string;
  onClose: () => void;
  onSelectFolder: (folder: DriveFolder) => void;
  onAuthError: () => void;
}

interface BreadcrumbItem {
  id: string;
  name: string;
}

export const DriveFolderPickerModal: React.FC<DriveFolderPickerModalProps> = ({
  isOpen,
  token,
  onClose,
  onSelectFolder,
  onAuthError,
}) => {
  const [breadcrumbs, setBreadcrumbs] = useState<BreadcrumbItem[]>([
    { id: 'root', name: 'My Drive' },
  ]);
  const [folders, setFolders] = useState<DriveFolder[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [directInput, setDirectInput] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const currentFolder = breadcrumbs[breadcrumbs.length - 1];

  const loadFolders = async (parentId?: string, query?: string) => {
    setLoading(true);
    setError(null);
    try {
      const result = await listDriveFolders(token, {
        parentId,
        searchQuery: query,
      });
      setFolders(result);
    } catch (err: unknown) {
      if (err instanceof Error && err.name === 'GoogleAuthExpiredError') {
        onAuthError();
        return;
      }
      setError(err instanceof Error ? err.message : 'Gagal memuatkan folder Google Drive.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (!isOpen) return;
    setSearchQuery('');
    setDirectInput('');
    setBreadcrumbs([{ id: 'root', name: 'My Drive' }]);
    void loadFolders('root');
  }, [isOpen]);

  if (!isOpen) return null;

  const handleSearch = (e: React.FormEvent) => {
    e.preventDefault();
    if (searchQuery.trim()) {
      void loadFolders(undefined, searchQuery.trim());
    } else {
      void loadFolders(currentFolder.id);
    }
  };

  const handleOpenFolder = (folder: DriveFolder) => {
    setSearchQuery('');
    setBreadcrumbs((prev) => [...prev, { id: folder.id, name: folder.name }]);
    void loadFolders(folder.id);
  };

  const handleBreadcrumbClick = (index: number) => {
    setSearchQuery('');
    const nextTrail = breadcrumbs.slice(0, index + 1);
    setBreadcrumbs(nextTrail);
    void loadFolders(nextTrail[nextTrail.length - 1].id);
  };

  const handleDirectResolve = async (e: React.FormEvent) => {
    e.preventDefault();
    const folderId = extractDriveIdFromInput(directInput);
    if (!folderId) {
      setError('Sila masukkan pautan atau ID folder Google Drive yang sah.');
      return;
    }
    setLoading(true);
    setError(null);
    try {
      const folder = await getDriveFolderMetadata(token, folderId);
      onSelectFolder(folder);
      onClose();
    } catch (err: unknown) {
      if (err instanceof Error && err.name === 'GoogleAuthExpiredError') {
        onAuthError();
        return;
      }
      setError(err instanceof Error ? err.message : 'Folder tidak ditemui.');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="drive-picker-title"
    >
      <div className="w-full max-w-2xl rounded-xl border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 id="drive-picker-title" className="text-base font-semibold text-slate-900">
              Pilih Folder Google Drive
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Semak imbas folder atau tampal pautan folder yang mengandungi dokumen PDF.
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

        <div className="space-y-4 p-6">
          <form onSubmit={handleDirectResolve} className="flex flex-col gap-2 sm:flex-row">
            <div className="relative flex-1">
              <Link2 className="pointer-events-none absolute top-1/2 left-3 h-4 w-4 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={directInput}
                onChange={(e) => setDirectInput(e.target.value)}
                placeholder="Tampal pautan URL atau ID Folder Drive (pilihan)..."
                className="h-10 w-full rounded-lg border border-slate-200 bg-slate-50 pr-3 pl-9 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:bg-white focus:outline-none"
              />
            </div>
            <button
              type="submit"
              disabled={!directInput.trim() || loading}
              className="h-10 shrink-0 rounded-lg border border-slate-200 bg-white px-4 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
            >
              Guna Pautan Ini
            </button>
          </form>

          <form onSubmit={handleSearch} className="flex gap-2">
            <div className="relative flex-1">
              <Search className="pointer-events-none absolute top-1/2 left-3 h-4 w-4 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari nama folder dalam Google Drive..."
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

          <div className="flex flex-wrap items-center gap-1 border-b border-slate-100 pb-2 text-xs text-slate-600">
            {breadcrumbs.length > 1 && (
              <button
                type="button"
                onClick={() => handleBreadcrumbClick(breadcrumbs.length - 2)}
                className="mr-1 inline-flex items-center gap-1 rounded px-1.5 py-1 text-slate-600 hover:bg-slate-100 hover:text-slate-900"
              >
                <ArrowLeft className="h-3.5 w-3.5" />
                <span>Kembali</span>
              </button>
            )}
            {breadcrumbs.map((crumb, idx) => (
              <React.Fragment key={crumb.id}>
                {idx > 0 && <ChevronRight className="h-3.5 w-3.5 text-slate-400" />}
                <button
                  type="button"
                  onClick={() => handleBreadcrumbClick(idx)}
                  className={`rounded px-1.5 py-1 font-medium ${
                    idx === breadcrumbs.length - 1
                      ? 'text-slate-900'
                      : 'text-slate-500 hover:bg-slate-100 hover:text-slate-800'
                  }`}
                >
                  {crumb.name}
                </button>
              </React.Fragment>
            ))}
          </div>

          {error && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-sm text-red-700">
              {error}
            </div>
          )}

          <div className="max-h-72 divide-y divide-slate-100 overflow-y-auto rounded-lg border border-slate-200">
            {loading ? (
              <div className="flex items-center justify-center gap-2 py-12 text-sm text-slate-500">
                <Loader2 className="h-4 w-4 animate-spin text-emerald-700" />
                <span>Memuatkan senarai folder...</span>
              </div>
            ) : folders.length === 0 ? (
              <div className="py-12 text-center text-sm text-slate-500">
                Tiada subfolder ditemui di lokasi ini.
              </div>
            ) : (
              folders.map((folder) => (
                <div
                  key={folder.id}
                  className="flex items-center justify-between gap-3 px-4 py-2.5 hover:bg-slate-50"
                >
                  <button
                    type="button"
                    onClick={() => handleOpenFolder(folder)}
                    className="flex min-w-0 flex-1 items-center gap-2.5 text-left"
                  >
                    <Folder className="h-4 w-4 shrink-0 text-amber-600" />
                    <span className="truncate text-sm font-medium text-slate-800">
                      {folder.name}
                    </span>
                  </button>
                  <div className="flex shrink-0 items-center gap-2">
                    <button
                      type="button"
                      onClick={() => handleOpenFolder(folder)}
                      className="rounded-md px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-200/60 hover:text-slate-900 whitespace-nowrap"
                    >
                      Buka
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onSelectFolder(folder);
                        onClose();
                      }}
                      className="rounded-md bg-emerald-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-emerald-800 whitespace-nowrap"
                    >
                      Pilih Folder
                    </button>
                  </div>
                </div>
              ))
            )}
          </div>
        </div>

        <div className="flex items-center justify-between border-t border-slate-200 bg-slate-50 px-6 py-3 rounded-b-xl">
          <div className="text-xs text-slate-500">
            Folder semasa: <span className="font-medium text-slate-800">{currentFolder.name}</span>
          </div>
          <div className="flex items-center gap-2">
            {currentFolder.id !== 'root' && (
              <button
                type="button"
                onClick={() => {
                  onSelectFolder({ id: currentFolder.id, name: currentFolder.name });
                  onClose();
                }}
                className="h-9 rounded-lg bg-emerald-700 px-4 text-xs font-medium text-white hover:bg-emerald-800 whitespace-nowrap"
              >
                Guna Folder Semasa
              </button>
            )}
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
    </div>
  );
};
