import React, { useState } from 'react';
import { Plus, Trash2, RefreshCw, ArrowUp, ArrowDown } from 'lucide-react';
import type { ColumnDefinition, SystemFieldKey } from '../types';
import { COLUMN_PRESETS, createColumnsFromHeaders, createColumnsFromPreset } from '../data/presets';

interface ColumnConfigPanelProps {
  columns: ColumnDefinition[];
  sheetHeaders: string[];
  customInstructions: string;
  onChangeColumns: (next: ColumnDefinition[]) => void;
  onChangeCustomInstructions: (next: string) => void;
}

export const ColumnConfigPanel: React.FC<ColumnConfigPanelProps> = ({
  columns,
  sheetHeaders,
  customInstructions,
  onChangeColumns,
  onChangeCustomInstructions,
}) => {
  const [newColName, setNewColName] = useState('');
  const [newColDesc, setNewColDesc] = useState('');

  const handleAddColumn = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newColName.trim()) return;
    const next: ColumnDefinition = {
      id: `col_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      name: newColName.trim(),
      description: newColDesc.trim(),
      systemKey: 'none',
    };
    onChangeColumns([...columns, next]);
    setNewColName('');
    setNewColDesc('');
  };

  const handleUpdateColumn = (id: string, patch: Partial<ColumnDefinition>) => {
    onChangeColumns(columns.map((c) => (c.id === id ? { ...c, ...patch } : c)));
  };

  const handleRemoveColumn = (id: string) => {
    if (columns.length <= 1) return;
    onChangeColumns(columns.filter((c) => c.id !== id));
  };

  const handleMove = (index: number, direction: -1 | 1) => {
    const target = index + direction;
    if (target < 0 || target >= columns.length) return;
    const copy = [...columns];
    const [item] = copy.splice(index, 1);
    copy.splice(target, 0, item);
    onChangeColumns(copy);
  };

  return (
    <div className="space-y-6">
      <div className="rounded-xl border border-slate-200 bg-white p-6">
        <div className="flex flex-col gap-4 border-b border-slate-100 pb-5 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Templat & Penyelarasan Lajur Google Sheet
            </h2>
            <p className="mt-1 text-sm text-slate-500">
              Tentukan medan yang perlu dibaca daripada dokumen PDF supaya sepadan dengan lajur
              dalam Google Sheet anda.
            </p>
          </div>
          {sheetHeaders.length > 0 && (
            <button
              type="button"
              onClick={() => onChangeColumns(createColumnsFromHeaders(sheetHeaders, columns))}
              className="inline-flex h-9 shrink-0 items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <RefreshCw className="h-3.5 w-3.5 text-emerald-700" />
              <span>Segerakkan daripada Header Sheet ({sheetHeaders.length})</span>
            </button>
          )}
        </div>

        <div className="mt-5 grid grid-cols-1 gap-3 md:grid-cols-3">
          {COLUMN_PRESETS.map((preset) => (
            <button
              key={preset.id}
              type="button"
              onClick={() => onChangeColumns(createColumnsFromPreset(preset))}
              className="flex flex-col items-start rounded-lg border border-slate-200 bg-slate-50/70 p-4 text-left transition-colors hover:border-emerald-700/50 hover:bg-emerald-50/30"
            >
              <span className="text-sm font-semibold text-slate-900">{preset.label}</span>
              <span className="mt-1 text-xs leading-relaxed text-slate-600">
                {preset.description}
              </span>
              <span className="mt-2 font-mono text-xs text-emerald-700 tabular-nums">
                {preset.columns.length} lajur
              </span>
            </button>
          ))}
        </div>
      </div>

      <div className="rounded-xl border border-slate-200 bg-white p-6">
        <h3 className="text-sm font-semibold text-slate-900">Senarai Lajur Semasa</h3>
        <p className="mt-1 text-xs text-slate-500">
          Lajur bertanda &ldquo;Auto&rdquo; diisi secara automatik daripada maklumat fail Google
          Drive tanpa perlu diekstrak daripada teks PDF.
        </p>

        <div className="mt-4 overflow-x-auto rounded-lg border border-slate-200">
          <table className="w-full min-w-[720px] border-collapse text-left text-sm">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
                <th className="w-12 px-3 py-2.5 text-center">#</th>
                <th className="w-52 px-3 py-2.5">Nama Lajur Sheet</th>
                <th className="px-3 py-2.5">Petunjuk Pengekstrakan (AI)</th>
                <th className="w-48 px-3 py-2.5">Sumber Nilai</th>
                <th className="w-28 px-3 py-2.5 text-right">Tindakan</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {columns.map((col, idx) => (
                <tr key={col.id} className="hover:bg-slate-50/60">
                  <td className="px-3 py-2 text-center font-mono text-xs text-slate-400 tabular-nums">
                    {idx + 1}
                  </td>
                  <td className="px-3 py-2">
                    <input
                      type="text"
                      value={col.name}
                      onChange={(e) => handleUpdateColumn(col.id, { name: e.target.value })}
                      className="h-9 w-full rounded-md border border-slate-200 bg-white px-2.5 text-sm font-medium text-slate-900 focus:border-emerald-700 focus:outline-none"
                    />
                  </td>
                  <td className="px-3 py-2">
                    <input
                      type="text"
                      value={col.description}
                      onChange={(e) => handleUpdateColumn(col.id, { description: e.target.value })}
                      placeholder="Contoh: format DD/MM/YYYY atau nombor rujukan penuh"
                      disabled={col.systemKey !== 'none'}
                      className="h-9 w-full rounded-md border border-slate-200 bg-white px-2.5 text-xs text-slate-700 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none disabled:bg-slate-50 disabled:text-slate-400"
                    />
                  </td>
                  <td className="px-3 py-2">
                    <select
                      value={col.systemKey}
                      onChange={(e) =>
                        handleUpdateColumn(col.id, {
                          systemKey: e.target.value as SystemFieldKey,
                        })
                      }
                      className="h-9 w-full rounded-md border border-slate-200 bg-white px-2 text-xs text-slate-700 focus:border-emerald-700 focus:outline-none"
                    >
                      <option value="none">Ekstrak daripada PDF</option>
                      <option value="fileName">Auto: Nama Fail PDF</option>
                      <option value="fileId">Auto: ID Fail Drive</option>
                      <option value="updatedAt">Auto: Tarikh Kemaskini</option>
                    </select>
                  </td>
                  <td className="px-3 py-2 text-right">
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => handleMove(idx, -1)}
                        disabled={idx === 0}
                        className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800 disabled:opacity-30"
                        aria-label="Naikkan lajur"
                      >
                        <ArrowUp className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() => handleMove(idx, 1)}
                        disabled={idx === columns.length - 1}
                        className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800 disabled:opacity-30"
                        aria-label="Turunkan lajur"
                      >
                        <ArrowDown className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() => handleRemoveColumn(col.id)}
                        disabled={columns.length <= 1}
                        className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600 disabled:opacity-30"
                        aria-label="Padam lajur"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <form onSubmit={handleAddColumn} className="mt-4 flex flex-col gap-2 sm:flex-row">
          <input
            type="text"
            value={newColName}
            onChange={(e) => setNewColName(e.target.value)}
            placeholder="Nama lajur baharu..."
            className="h-10 flex-1 rounded-lg border border-slate-200 px-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none sm:max-w-xs"
          />
          <input
            type="text"
            value={newColDesc}
            onChange={(e) => setNewColDesc(e.target.value)}
            placeholder="Penerangan ringkas untuk AI (pilihan)..."
            className="h-10 flex-1 rounded-lg border border-slate-200 px-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
          />
          <button
            type="submit"
            disabled={!newColName.trim()}
            className="inline-flex h-10 shrink-0 items-center justify-center gap-1.5 rounded-lg bg-slate-900 px-4 text-sm font-medium text-white hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap"
          >
            <Plus className="h-4 w-4" />
            <span>Tambah Lajur</span>
          </button>
        </form>

        <div className="mt-6 border-t border-slate-100 pt-5">
          <label className="mb-1.5 block text-xs font-medium text-slate-700">
            Arahan Tambahan Pengekstrakan (Pilihan)
          </label>
          <textarea
            value={customInstructions}
            onChange={(e) => onChangeCustomInstructions(e.target.value)}
            rows={2}
            placeholder="Contoh: Abaikan cop pengesahan yang kabur; tuliskan tarikh dalam format DD/MM/YYYY; jika pemilik lebih daripada seorang, pisahkan dengan tanda koma."
            className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:outline-none"
          />
        </div>
      </div>
    </div>
  );
};
