import type {
  ColumnDefinition,
  DriveFolder,
  DrivePdfFile,
  SpreadsheetMetadata,
  SpreadsheetSummary,
} from '../types';

export class GoogleAuthExpiredError extends Error {
  constructor(message = 'Sesi akses Google telah tamat tempoh. Sila log masuk semula.') {
    super(message);
    this.name = 'GoogleAuthExpiredError';
  }
}

async function googleFetch(url: string, token: string, init?: RequestInit): Promise<Response> {
  const res = await fetch(url, {
    ...init,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(init?.headers || {}),
    },
  });

  if (res.status === 401) {
    throw new GoogleAuthExpiredError();
  }

  return res;
}

export function extractDriveIdFromInput(input: string): string {
  const trimmed = input.trim();
  if (!trimmed) return '';

  // Match folder URLs: https://drive.google.com/drive/folders/<ID> or /u/0/folders/<ID>
  const folderMatch = trimmed.match(/\/folders\/([a-zA-Z0-9_-]{8,})/);
  if (folderMatch?.[1]) return folderMatch[1];

  // Match spreadsheet URLs: https://docs.google.com/spreadsheets/d/<ID>/edit
  const sheetMatch = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{8,})/);
  if (sheetMatch?.[1]) return sheetMatch[1];

  // Match ?id=<ID>
  const queryIdMatch = trimmed.match(/[?&]id=([a-zA-Z0-9_-]{8,})/);
  if (queryIdMatch?.[1]) return queryIdMatch[1];

  return trimmed;
}

export async function listDriveFolders(
  token: string,
  options?: { parentId?: string; searchQuery?: string }
): Promise<DriveFolder[]> {
  const clauses: string[] = [
    "mimeType = 'application/vnd.google-apps.folder'",
    'trashed = false',
  ];

  if (options?.searchQuery?.trim()) {
    const safeQuery = options.searchQuery.trim().replace(/'/g, "\\'");
    clauses.push(`name contains '${safeQuery}'`);
  } else if (options?.parentId) {
    const safeParent = options.parentId.replace(/'/g, "\\'");
    clauses.push(`'${safeParent}' in parents`);
  } else {
    clauses.push("'root' in parents");
  }

  const params = new URLSearchParams({
    q: clauses.join(' and '),
    fields: 'files(id,name,modifiedTime)',
    orderBy: 'name',
    pageSize: '50',
    supportsAllDrives: 'true',
    includeItemsFromAllDrives: 'true',
  });

  const res = await googleFetch(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    token
  );
  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal memuatkan senarai folder Google Drive (${res.status}): ${err}`);
  }
  const data = (await res.json()) as { files?: DriveFolder[] };
  return data.files ?? [];
}

export async function getDriveFolderMetadata(token: string, folderId: string): Promise<DriveFolder> {
  const params = new URLSearchParams({
    fields: 'id,name,mimeType,modifiedTime',
    supportsAllDrives: 'true',
  });
  const res = await googleFetch(
    `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(folderId)}?${params.toString()}`,
    token
  );
  if (!res.ok) {
    throw new Error('Folder Google Drive tidak ditemui atau tiada kebenaran akses.');
  }
  const data = (await res.json()) as DriveFolder & { mimeType?: string };
  if (data.mimeType && data.mimeType !== 'application/vnd.google-apps.folder') {
    throw new Error('ID yang dimasukkan bukan folder Google Drive.');
  }
  return { id: data.id, name: data.name, modifiedTime: data.modifiedTime };
}

export async function listFolderPdfs(token: string, folderId: string): Promise<DrivePdfFile[]> {
  const safeFolderId = folderId.replace(/'/g, "\\'");
  const allFiles: DrivePdfFile[] = [];
  let pageToken: string | undefined;

  do {
    const params = new URLSearchParams({
      q: `'${safeFolderId}' in parents and mimeType = 'application/pdf' and trashed = false`,
      fields: 'nextPageToken,files(id,name,size,modifiedTime,webViewLink)',
      orderBy: 'modifiedTime desc',
      pageSize: '100',
      supportsAllDrives: 'true',
      includeItemsFromAllDrives: 'true',
    });
    if (pageToken) {
      params.set('pageToken', pageToken);
    }

    const res = await googleFetch(
      `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
      token
    );
    if (!res.ok) {
      const err = await res.text();
      throw new Error(`Gagal menyenaraikan fail PDF (${res.status}): ${err}`);
    }
    const data = (await res.json()) as {
      files?: DrivePdfFile[];
      nextPageToken?: string;
    };
    if (data.files) {
      allFiles.push(...data.files);
    }
    pageToken = data.nextPageToken;
  } while (pageToken && allFiles.length < 300);

  return allFiles;
}

export async function listSpreadsheets(
  token: string,
  searchQuery?: string
): Promise<SpreadsheetSummary[]> {
  const clauses: string[] = [
    "mimeType = 'application/vnd.google-apps.spreadsheet'",
    'trashed = false',
  ];
  if (searchQuery?.trim()) {
    const safeQuery = searchQuery.trim().replace(/'/g, "\\'");
    clauses.push(`name contains '${safeQuery}'`);
  }

  const params = new URLSearchParams({
    q: clauses.join(' and '),
    fields: 'files(id,name,modifiedTime,webViewLink)',
    orderBy: 'modifiedTime desc',
    pageSize: '30',
    supportsAllDrives: 'true',
    includeItemsFromAllDrives: 'true',
  });

  const res = await googleFetch(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    token
  );
  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal memuatkan senarai Google Sheets (${res.status}): ${err}`);
  }
  const data = (await res.json()) as { files?: SpreadsheetSummary[] };
  return data.files ?? [];
}

export async function getSpreadsheetMetadata(
  token: string,
  spreadsheetId: string
): Promise<SpreadsheetMetadata> {
  const params = new URLSearchParams({
    fields: 'spreadsheetId,spreadsheetUrl,properties.title,sheets.properties(sheetId,title,index)',
  });

  const res = await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?${params.toString()}`,
    token
  );
  if (!res.ok) {
    throw new Error('Google Sheet tidak ditemui atau tiada kebenaran akses.');
  }

  const data = (await res.json()) as {
    spreadsheetId: string;
    spreadsheetUrl: string;
    properties?: { title?: string };
    sheets?: Array<{ properties?: { sheetId?: number; title?: string; index?: number } }>;
  };

  const sheets = (data.sheets ?? [])
    .map((s) => ({
      sheetId: s.properties?.sheetId ?? 0,
      title: s.properties?.title ?? 'Sheet1',
      index: s.properties?.index ?? 0,
    }))
    .sort((a, b) => a.index - b.index);

  return {
    spreadsheetId: data.spreadsheetId,
    title: data.properties?.title ?? 'Tanpa Tajuk',
    spreadsheetUrl: data.spreadsheetUrl,
    sheets,
  };
}

export async function readSheetValues(
  token: string,
  spreadsheetId: string,
  sheetTitle: string
): Promise<{ headers: string[]; rows: string[][] }> {
  const safeRange = `'${sheetTitle.replace(/'/g, "''")}'!A1:ZZ500`;
  const res = await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(safeRange)}`,
    token
  );
  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal membaca data daripada tab "${sheetTitle}" (${res.status}): ${err}`);
  }
  const data = (await res.json()) as { values?: string[][] };
  const allRows = data.values ?? [];
  if (allRows.length === 0) {
    return { headers: [], rows: [] };
  }
  const headers = allRows[0].map((cell) => String(cell ?? '').trim());
  const rows = allRows.slice(1).map((r) => r.map((cell) => String(cell ?? '')));
  return { headers, rows };
}

export async function createSpreadsheet(
  token: string,
  title: string,
  sheetTitle: string,
  headers: string[]
): Promise<SpreadsheetMetadata> {
  const createRes = await googleFetch('https://sheets.googleapis.com/v4/spreadsheets', token, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      properties: { title },
      sheets: [{ properties: { title: sheetTitle } }],
    }),
  });

  if (!createRes.ok) {
    const err = await createRes.text();
    throw new Error(`Gagal mencipta Google Sheet baharu (${createRes.status}): ${err}`);
  }

  const created = (await createRes.json()) as {
    spreadsheetId: string;
    spreadsheetUrl: string;
    properties?: { title?: string };
    sheets?: Array<{ properties?: { sheetId?: number; title?: string; index?: number } }>;
  };

  if (headers.length > 0) {
    await writeSheetHeaders(token, created.spreadsheetId, sheetTitle, headers);
  }

  return {
    spreadsheetId: created.spreadsheetId,
    title: created.properties?.title ?? title,
    spreadsheetUrl: created.spreadsheetUrl,
    sheets: (created.sheets ?? []).map((s) => ({
      sheetId: s.properties?.sheetId ?? 0,
      title: s.properties?.title ?? sheetTitle,
      index: s.properties?.index ?? 0,
    })),
  };
}

export async function writeSheetHeaders(
  token: string,
  spreadsheetId: string,
  sheetTitle: string,
  headers: string[]
): Promise<void> {
  const safeRange = `'${sheetTitle.replace(/'/g, "''")}'!A1`;
  const res = await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(safeRange)}?valueInputOption=USER_ENTERED`,
    token,
    {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        range: safeRange,
        majorDimension: 'ROWS',
        values: [headers],
      }),
    }
  );
  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal menulis tajuk lajur ke Sheet (${res.status}): ${err}`);
  }
}

export async function appendSheetRows(
  token: string,
  spreadsheetId: string,
  sheetTitle: string,
  rows: string[][]
): Promise<{ updatedRows: number }> {
  const safeRange = `'${sheetTitle.replace(/'/g, "''")}'!A1`;
  const res = await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(safeRange)}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    token,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        majorDimension: 'ROWS',
        values: rows,
      }),
    }
  );

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal mengemaskini Google Sheet (${res.status}): ${err}`);
  }

  const data = (await res.json()) as {
    updates?: { updatedRows?: number };
  };
  return { updatedRows: data.updates?.updatedRows ?? rows.length };
}

export async function extractPdfViaServer(
  token: string,
  params: {
    fileId: string;
    fileName: string;
    columns: ColumnDefinition[];
    customInstructions?: string;
  }
): Promise<{
  fileId: string;
  fileName: string;
  documentSummary: string;
  rows: Array<Record<string, string>>;
}> {
  const res = await fetch('/api/extract-pdf', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${token}`,
    },
    body: JSON.stringify({
      fileId: params.fileId,
      fileName: params.fileName,
      columns: params.columns.map((c) => ({
        name: c.name,
        description: c.description,
        isSystem: c.systemKey !== 'none',
      })),
      customInstructions: params.customInstructions,
    }),
  });

  if (res.status === 401) {
    throw new GoogleAuthExpiredError();
  }

  const data = (await res.json()) as {
    error?: string;
    fileId?: string;
    fileName?: string;
    documentSummary?: string;
    rows?: Array<Record<string, string>>;
  };

  if (!res.ok) {
    throw new Error(data.error || `Ralat pengekstrakan PDF (${res.status}).`);
  }

  return {
    fileId: data.fileId ?? params.fileId,
    fileName: data.fileName ?? params.fileName,
    documentSummary: data.documentSummary ?? '',
    rows: data.rows ?? [],
  };
}
