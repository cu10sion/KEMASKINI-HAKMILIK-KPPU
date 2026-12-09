import React from 'react';
import { AlertTriangle, FileSpreadsheet, Loader2, X } from 'lucide-react';
import type { ExtractedRow } from '../types';

export interface CellUpdatePreviewItem {
  rowNumber: number;
  cellA1: string;
  matchColumnValue: string;
  currentTargetValue: string;
  newTargetValue: string;
  fileName: string;
}

interface ConfirmSheetWriteModalProps {
  isOpen: boolean;
  mode: 'crosscheck' | 'append';
  spreadsheetTitle: string;
  sheetTabName: string;
  // Append mode props
  rowsToWrite?: ExtractedRow[];
  willWriteHeaders?: boolean;
  columnNames?: string[];
  // Crosscheck mode props
  matchColumnLetter?: string;
  targetColumnLetter?: string;
  targetColumnHeader?: string;
  cellUpdates?: CellUpdatePreviewItem[];
  isSubmitting: boolean;
  onCancel: () => void;
  onConfirm: () => void;
}

export const ConfirmSheetWriteModal: React.FC<ConfirmSheetWriteModalProps> = ({
  isOpen,
  mode,
  spreadsheetTitle,
  sheetTabName,
  rowsToWrite = [],
  willWriteHeaders = false,
  columnNames = [],
  matchColumnLetter = 'D',
  targetColumnLetter = 'U',
  targetColumnHeader = 'ID Hakmilik Baru',
  cellUpdates = [],
  isSubmitting,
  onCancel,
  onConfirm,
}) => {
  if (!isOpen) return null;

  const uniqueFiles = Array.from(
    new Set(
      mode === 'crosscheck'
        ? cellUpdates.map((u) => u.fileName)
        : rowsToWrite.map((r) => r.fileName)
    )
  );

  const overwriteCount = cellUpdates.filter((u) => u.currentTargetValue.trim().length > 0).length;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-write-title"
    >
      <div className="w-full max-w-xl rounded-xl border border-slate-200 bg-white shadow-xl">
        <div className="flex items-start justify-between border-b border-slate-200 px-6 py-4">
          <div className="flex items-start gap-3">
            <div className="mt-0.5 rounded-lg bg-amber-50 p-2 text-amber-700">
              <AlertTriangle className="h-5 w-5" />
            </div>
            <div>
              <h2 id="confirm-write-title" className="text-base font-semibold text-slate-900">
                {mode === 'crosscheck'
                  ? `Sahkan Kemas Kini Lajur ${targetColumnLetter}`
                  : 'Sahkan Kemas Kini Google Sheet'}
              </h2>
              <p className="mt-0.5 text-xs text-slate-500">
                Sila semak butiran perubahan sebelum data ditulis ke hamparan anda.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onCancel}
            disabled={isSubmitting}
            className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            aria-label="Tutup"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-4 p-6 text-sm">
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-4 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs text-slate-500">Fail Sasaran</span>
              <span className="inline-flex items-center gap-1.5 font-medium text-slate-900">
                <FileSpreadsheet className="h-4 w-4 text-emerald-700" />
                {spreadsheetTitle}
              </span>
            </div>
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs text-slate-500">Tab Lembaran</span>
              <span className="font-mono text-xs font-medium text-slate-800">{sheetTabName}</span>
            </div>

            {mode === 'crosscheck' ? (
              <>
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs text-slate-500">Lajur Dikemaskini</span>
                  <span className="font-mono text-xs font-semibold text-slate-900">
                    Lajur {targetColumnLetter} ({targetColumnHeader})
                  </span>
                </div>
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs text-slate-500">Bilangan Sel Dikemaskini</span>
                  <span className="font-mono font-semibold text-emerald-700 tabular-nums">
                    {cellUpdates.length} sel
                  </span>
                </div>
                {overwriteCount > 0 && (
                  <div className="border-t border-slate-200 pt-2 text-xs text-amber-800">
                    Perhatian: {overwriteCount} sel dalam Lajur {targetColumnLetter} sudah mempunyai
                    nilai sedia ada dan akan ditulis ganti.
                  </div>
                )}
              </>
            ) : (
              <>
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs text-slate-500">Bilangan Baris Baharu</span>
                  <span className="font-mono font-semibold text-emerald-700 tabular-nums">
                    {rowsToWrite.length} baris
                  </span>
                </div>
                {willWriteHeaders && (
                  <div className="border-t border-slate-200 pt-2 text-xs text-amber-800">
                    Tab ini masih kosong. Baris tajuk ({columnNames.length} lajur) akan turut
                    ditulis di baris pertama.
                  </div>
                )}
              </>
            )}
          </div>

          {mode === 'crosscheck' ? (
            <div>
              <div className="mb-1.5 text-xs font-medium text-slate-700">
                Senarai Sel yang Akan Dikemaskini ({cellUpdates.length}):
              </div>
              <div className="max-h-52 overflow-y-auto rounded-lg border border-slate-200 bg-white">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="px-3 py-2">Sel</th>
                      <th className="px-3 py-2">Rujukan Lajur {matchColumnLetter}</th>
                      <th className="px-3 py-2">Nilai Semasa</th>
                      <th className="px-3 py-2">Nilai Baharu</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {cellUpdates.map((item) => (
                      <tr key={item.cellA1}>
                        <td className="px-3 py-2 font-mono font-semibold text-slate-900 tabular-nums">
                          {item.cellA1}
                        </td>
                        <td className="px-3 py-2 text-slate-700">{item.matchColumnValue || '-'}</td>
                        <td className="px-3 py-2 text-slate-400">
                          {item.currentTargetValue || '(kosong)'}
                        </td>
                        <td className="px-3 py-2 font-medium text-emerald-800">
                          {item.newTargetValue}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          ) : (
            <div>
              <div className="mb-1.5 text-xs font-medium text-slate-700">
                Dokumen PDF yang akan direkodkan ({uniqueFiles.length} fail):
              </div>
              <ul className="max-h-36 divide-y divide-slate-100 overflow-y-auto rounded-lg border border-slate-200 bg-white">
                {uniqueFiles.map((fileName) => (
                  <li key={fileName} className="truncate px-3 py-2 text-xs text-slate-700">
                    {fileName}
                  </li>
                ))}
              </ul>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-3 border-t border-slate-200 bg-slate-50 px-6 py-4 rounded-b-xl">
          <button
            type="button"
            onClick={onCancel}
            disabled={isSubmitting}
            className="h-10 rounded-lg border border-slate-200 bg-white px-4 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
          >
            Batal
          </button>
          <button
            type="button"
            onClick={onConfirm}
            disabled={isSubmitting}
            className="inline-flex h-10 items-center gap-2 rounded-lg bg-emerald-700 px-5 text-sm font-medium text-white hover:bg-emerald-800 disabled:opacity-50 whitespace-nowrap"
          >
            {isSubmitting && <Loader2 className="h-4 w-4 animate-spin" />}
            <span>
              {mode === 'crosscheck'
                ? `Sahkan & Lengkapkan Lajur ${targetColumnLetter}`
                : 'Sahkan & Kemaskini Sheet'}
            </span>
          </button>
        </div>
      </div>
    </div>
  );
};
