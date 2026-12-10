export interface DriveFolder {
  id: string;
  name: string;
  modifiedTime?: string;
}

export interface DrivePdfFile {
  id: string;
  name: string;
  size?: string;
  modifiedTime?: string;
  webViewLink?: string;
}

export interface SpreadsheetSummary {
  id: string;
  name: string;
  modifiedTime?: string;
  webViewLink?: string;
}

export interface SheetTab {
  sheetId: number;
  title: string;
  index: number;
}

export interface SpreadsheetMetadata {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl: string;
  sheets: SheetTab[];
}

export type SystemFieldKey = 'none' | 'fileName' | 'fileId' | 'updatedAt';

export type SyncMode = 'crosscheck' | 'append';

export type ExtractionEngine = 'local' | 'gemini';

export interface ColumnDefinition {
  id: string;
  name: string;
  description: string;
  systemKey: SystemFieldKey;
}

export interface ExtractedRow {
  rowKey: string;
  fileId: string;
  fileName: string;
  documentSummary: string;
  values: Record<string, string>;
  synced: boolean;
}

export interface CrossCheckRow {
  rowKey: string;
  fileId: string;
  fileName: string;
  documentSummary: string;
  extractedMatchValue: string;
  alternativeIdentifiers: string[];
  newHakmilikId: string;
  evidence: string;
  rawTextPreview?: string;
  candidateTokens?: string[];
  extractionEngineUsed?: ExtractionEngine;
  matchedSheetRowNumber: number | null; // 1-based row number in Google Sheet (data starts at 2)
  matchedReason: string;
  synced: boolean;
}

export interface ExtractionStatus {
  state: 'idle' | 'extracting' | 'done' | 'error';
  message?: string;
  summary?: string;
  rowCount?: number;
}

export interface ColumnPreset {
  id: string;
  label: string;
  description: string;
  columns: Omit<ColumnDefinition, 'id'>[];
}
