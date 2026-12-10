import express from 'express';
import type { Request, Response } from 'express';
import dotenv from 'dotenv';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';
import { GoogleGenAI, Type } from '@google/genai';
import {
  extractAppendRowsFromPdfBuffer,
  extractCrossCheckFromPdfBuffer,
  ScannedPdfNoTextError,
} from './serverPdfParser.ts';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT || 3000);
const MAX_PDF_BYTES = 20 * 1024 * 1024; // 20 MB limit for inline extraction

interface ColumnSpec {
  name: string;
  description?: string;
  isSystem?: boolean;
}

interface ExtractRequestBody {
  mode?: unknown;
  engine?: unknown;
  fileId?: unknown;
  fileName?: unknown;
  columns?: unknown;
  customInstructions?: unknown;
  matchColumnLetter?: unknown;
  matchColumnHeader?: unknown;
  targetColumnLetter?: unknown;
  targetColumnHeader?: unknown;
  sampleMatchValues?: unknown;
}

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY tidak dikonfigurasi pada pelayan.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

function isValidDriveFileId(id: string): boolean {
  return /^[a-zA-Z0-9_-]{8,128}$/.test(id);
}

interface ParsedGeminiErrorDetail {
  retryDelay?: string;
  violations?: Array<{ quotaMetric?: string; quotaId?: string; quotaValue?: string }>;
}

interface ParsedGeminiErrorBody {
  error?: {
    code?: number;
    message?: string;
    status?: string;
    details?: ParsedGeminiErrorDetail[];
  };
}

function tryParseGeminiBody(rawMessage: string): ParsedGeminiErrorBody | null {
  const jsonStart = rawMessage.indexOf('{');
  if (jsonStart < 0) return null;
  try {
    return JSON.parse(rawMessage.slice(jsonStart)) as ParsedGeminiErrorBody;
  } catch {
    return null;
  }
}

function parseGeminiApiError(error: unknown): {
  status: number;
  message: string;
  retryAfterSeconds?: number;
  isDailyQuota?: boolean;
} {
  const rawMessage =
    error instanceof Error
      ? error.message
      : typeof error === 'string'
      ? error
      : 'Ralat pelayan semasa memproses dokumen PDF.';

  const errObj = error as { status?: number; code?: number } | null;
  const numericStatus = Number(errObj?.status ?? errObj?.code ?? 0);

  const parsedBody = tryParseGeminiBody(rawMessage);
  const bodyCode = Number(parsedBody?.error?.code ?? 0);
  const bodyStatus = String(parsedBody?.error?.status ?? '').toUpperCase();
  const innerMessage = String(parsedBody?.error?.message ?? rawMessage);
  const low = innerMessage.toLowerCase();

  const isRateLimit =
    numericStatus === 429 ||
    bodyCode === 429 ||
    bodyStatus === 'RESOURCE_EXHAUSTED' ||
    low.includes('resource_exhausted') ||
    low.includes('quota exceeded') ||
    low.includes('rate limit');

  if (isRateLimit) {
    let retryAfterSeconds = 45;
    const details: ParsedGeminiErrorDetail[] = parsedBody?.error?.details ?? [];
    for (const d of details) {
      if (typeof d.retryDelay === 'string') {
        const match = d.retryDelay.match(/(\d+(?:\.\d+)?)/);
        if (match?.[1]) {
          retryAfterSeconds = Math.max(5, Math.ceil(Number(match[1])));
        }
      }
    }

    if (retryAfterSeconds === 45) {
      const msgMatch = innerMessage.match(/retry in\s+(\d+(?:\.\d+)?)s/i);
      if (msgMatch?.[1]) {
        retryAfterSeconds = Math.max(5, Math.ceil(Number(msgMatch[1])));
      }
    }

    const violations = details.flatMap((d) => d.violations ?? []);
    const rpmViolation = violations.find((v) =>
      String(v.quotaId ?? '').toLowerCase().includes('perminute')
    );
    const dayViolation = violations.find((v) =>
      String(v.quotaId ?? '').toLowerCase().includes('perday')
    );
    const isZeroLimit = violations.some((v) => String(v.quotaValue ?? '') === '0');
    const isDailyQuota = Boolean((dayViolation && !rpmViolation) || isZeroLimit);

    const rpmLimit = rpmViolation?.quotaValue || '5';
    const message = isDailyQuota
      ? 'Had kuota harian Gemini API (Free Tier) telah habis. Anda boleh menaik taraf kepada kunci API berbayar di panel Settings > Secrets untuk kuota lebih tinggi.'
      : `Had kuota Gemini API Free Tier (${rpmLimit} permintaan/minit) dicapai. Sila tunggu ${retryAfterSeconds} saat sebelum mencuba semula.`;

    return {
      status: 429,
      message,
      retryAfterSeconds,
      isDailyQuota,
    };
  }

  if (
    numericStatus === 403 ||
    bodyCode === 403 ||
    bodyStatus === 'PERMISSION_DENIED' ||
    low.includes('api_key_invalid') ||
    low.includes('permission_denied')
  ) {
    return {
      status: 403,
      message:
        'Kunci Gemini API tidak sah atau tiada kebenaran. Sila semak kunci API anda di panel Settings > Secrets.',
    };
  }

  return {
    status: numericStatus >= 400 && numericStatus < 600 ? numericStatus : 500,
    message: innerMessage.slice(0, 350),
  };
}

async function downloadDrivePdfBuffer(
  fileId: string,
  authHeader: string
): Promise<{ pdfBuffer?: Buffer; errorStatus?: number; errorMessage?: string }> {
  const driveUrl = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media&supportsAllDrives=true`;
  const driveRes = await fetch(driveUrl, {
    headers: {
      Authorization: authHeader,
    },
  });

  if (driveRes.status === 401 || driveRes.status === 403) {
    return {
      errorStatus: driveRes.status,
      errorMessage: 'Sesi Google telah tamat tempoh atau tiada kebenaran membaca fail PDF ini.',
    };
  }

  if (!driveRes.ok) {
    const errText = await driveRes.text();
    return {
      errorStatus: driveRes.status,
      errorMessage: `Gagal memuat turun fail daripada Google Drive (${driveRes.status}): ${errText.slice(0, 200)}`,
    };
  }

  const contentLengthHeader = driveRes.headers.get('content-length');
  if (contentLengthHeader && Number(contentLengthHeader) > MAX_PDF_BYTES) {
    return {
      errorStatus: 413,
      errorMessage: 'Saiz fail PDF melebihi had 20 MB untuk pemprosesan terus.',
    };
  }

  const arrayBuffer = await driveRes.arrayBuffer();
  if (arrayBuffer.byteLength === 0) {
    return {
      errorStatus: 400,
      errorMessage: 'Fail PDF yang dimuat turun kosong.',
    };
  }
  if (arrayBuffer.byteLength > MAX_PDF_BYTES) {
    return {
      errorStatus: 413,
      errorMessage: 'Saiz fail PDF melebihi had 20 MB untuk pemprosesan terus.',
    };
  }

  return {
    pdfBuffer: Buffer.from(arrayBuffer),
  };
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '2mb' }));

  app.get('/api/health', (_req: Request, res: Response) => {
    res.json({ ok: true });
  });

  app.post('/api/extract-pdf', async (req: Request, res: Response) => {
    const authHeader = req.headers.authorization;
    if (!authHeader || !authHeader.startsWith('Bearer ')) {
      res.status(401).json({ error: 'Token akses Google diperlukan untuk memuat turun PDF.' });
      return;
    }

    const body = req.body as ExtractRequestBody;
    const mode = body.mode === 'crosscheck' ? 'crosscheck' : 'append';
    const engine = body.engine === 'gemini' ? 'gemini' : 'local';
    const fileId = typeof body.fileId === 'string' ? body.fileId.trim() : '';
    const fileName = typeof body.fileName === 'string' ? body.fileName.trim() : 'dokumen.pdf';
    const customInstructions =
      typeof body.customInstructions === 'string' ? body.customInstructions.trim() : '';

    if (!isValidDriveFileId(fileId)) {
      res.status(400).json({ error: 'ID fail Google Drive tidak sah.' });
      return;
    }

    try {
      const downloadResult = await downloadDrivePdfBuffer(fileId, authHeader);
      if (downloadResult.errorStatus || !downloadResult.pdfBuffer) {
        res.status(downloadResult.errorStatus ?? 500).json({
          error: downloadResult.errorMessage ?? 'Gagal memuat turun fail PDF.',
        });
        return;
      }

      const pdfBuffer = downloadResult.pdfBuffer;

      // Mode 1: Cross-check Column D & extract ID Hakmilik Baru for Column U
      if (mode === 'crosscheck') {
        const sampleMatchValues = Array.isArray(body.sampleMatchValues)
          ? body.sampleMatchValues
              .filter((v): v is string => typeof v === 'string' && v.trim().length > 0)
              .slice(0, 150)
          : [];

        if (engine === 'local') {
          const localResult = await extractCrossCheckFromPdfBuffer(
            pdfBuffer,
            fileName,
            sampleMatchValues
          );
          res.json({
            mode: 'crosscheck',
            engine: 'local',
            fileId,
            fileName,
            documentSummary: localResult.documentSummary,
            matches: localResult.matches,
            rawTextPreview: localResult.rawTextPreview,
            candidateTokens: localResult.candidateTokens,
          });
          return;
        }

        const ai = getGeminiClient();
        const base64Pdf = pdfBuffer.toString('base64');
        const matchColumnLetter =
          typeof body.matchColumnLetter === 'string' && body.matchColumnLetter.trim()
            ? body.matchColumnLetter.trim().toUpperCase()
            : 'D';
        const matchColumnHeader =
          typeof body.matchColumnHeader === 'string' && body.matchColumnHeader.trim()
            ? body.matchColumnHeader.trim()
            : `Lajur ${matchColumnLetter}`;
        const targetColumnLetter =
          typeof body.targetColumnLetter === 'string' && body.targetColumnLetter.trim()
            ? body.targetColumnLetter.trim().toUpperCase()
            : 'U';
        const targetColumnHeader =
          typeof body.targetColumnHeader === 'string' && body.targetColumnHeader.trim()
            ? body.targetColumnHeader.trim()
            : `ID Hakmilik Baru (Lajur ${targetColumnLetter})`;

        const sampleSection =
          sampleMatchValues.length > 0
            ? [
                `Contoh/senarai nilai rujukan sedia ada dalam Lajur ${matchColumnLetter} ("${matchColumnHeader}") di Google Sheet (gunakan format yang sepadan jika ditemui dalam dokumen PDF):`,
                sampleMatchValues.slice(0, 40).join(' | '),
              ].join('\n')
            : '';

        const promptText = [
          `Anda ialah pakar semakan silang dokumen hakmilik tanah (geran hakmilik, surat penggantian hakmilik, carian rasmi, atau dokumen KPPU).`,
          `Nama fail PDF: "${fileName}"`,
          ``,
          `Peraturan kerja pengguna:`,
          `- Cari "ID Hakmilik Lama" di dalam dokumen PDF ini untuk dipadankan dengan ID Hakmilik di Lajur ${matchColumnLetter} ("${matchColumnHeader}") dalam Google Sheet.`,
          `- Cari "ID Hakmilik Baru" di dalam dokumen PDF ini untuk diisikan ke dalam Lajur ${targetColumnLetter} ("${targetColumnHeader}") Google Sheet.`,
          `- Jika satu dokumen PDF mengandungi beberapa rekod pertukaran hakmilik (jadual berbilang baris), kembalikan setiap pasangan (ID Hakmilik Lama + ID Hakmilik Baru) dalam senarai "matches". Jika hanya satu hakmilik, kembalikan 1 item.`,
          ``,
          sampleSection,
          customInstructions ? `Arahan tambahan pengguna: ${customInstructions}` : '',
          ``,
          `Peraturan ketat pengekstrakan:`,
          `1. "matchValue" MESTILAH "ID Hakmilik Lama" (juga dikenali sebagai No. Hakmilik Lama / Hakmilik Asal / Hakmilik Terdahulu / Bekas Hakmilik) tepat seperti tercatat dalam PDF.`,
          `2. "newHakmilikId" MESTILAH "ID Hakmilik Baru" (juga dikenali sebagai No. Hakmilik Baharu / Hakmilik Sambungan / Hakmilik Terbaharu) tepat seperti tercatat dalam PDF.`,
          `3. Jangan sekali-kali tertukar antara ID Hakmilik Lama dan ID Hakmilik Baru, dan jangan reka nilai jika tiada dalam dokumen (pulangkan "").`,
          `4. Sertakan dalam "alternativeIdentifiers" variasi format ID Hakmilik Lama yang mungkin wujud pada PDF (contohnya nombor tanpa awalan atau dengan kod mukim/daerah) supaya pemadanan dengan Lajur ${matchColumnLetter} tepat.`,
        ]
          .filter(Boolean)
          .join('\n');

        const response = await ai.models.generateContent({
          model: 'gemini-4-hydrogen',
          contents: {
            parts: [
              {
                inlineData: {
                  mimeType: 'application/pdf',
                  data: base64Pdf,
                },
              },
              {
                text: promptText,
              },
            ],
          },
          config: {
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                documentSummary: {
                  type: Type.STRING,
                  description: 'Ringkasan ringkas dokumen PDF dalam 1 ayat Bahasa Melayu.',
                },
                matches: {
                  type: Type.ARRAY,
                  description: 'Senarai pasangan ID Hakmilik Lama dan ID Hakmilik Baru daripada PDF.',
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      matchValue: {
                        type: Type.STRING,
                        description: `ID Hakmilik Lama daripada PDF untuk dipadankan dengan Lajur ${matchColumnLetter} (${matchColumnHeader}).`,
                      },
                      alternativeIdentifiers: {
                        type: Type.ARRAY,
                        items: { type: Type.STRING },
                        description:
                          'Variasi format ID Hakmilik Lama atau nombor rujukan berkaitan pada dokumen untuk semakan silang tambahan.',
                      },
                      newHakmilikId: {
                        type: Type.STRING,
                        description: `ID Hakmilik Baru daripada PDF untuk diisi ke dalam Lajur ${targetColumnLetter}.`,
                      },
                      evidence: {
                        type: Type.STRING,
                        description:
                          'Petikan ringkas daripada dokumen yang menunjukkan ID Hakmilik Lama dan ID Hakmilik Baru tersebut.',
                      },
                    },
                  },
                },
              },
            },
          },
        });

        const rawText = (response.text ?? '{}').trim();
        let parsed: {
          documentSummary?: string;
          matches?: Array<{
            matchValue?: unknown;
            alternativeIdentifiers?: unknown;
            newHakmilikId?: unknown;
            evidence?: unknown;
          }>;
        } = {};

        try {
          parsed = JSON.parse(rawText) as typeof parsed;
        } catch {
          res.status(502).json({
            error: 'Jawapan model AI tidak berada dalam format JSON yang sah.',
          });
          return;
        }

        const rawMatches =
          Array.isArray(parsed.matches) && parsed.matches.length > 0 ? parsed.matches : [{}];

        const matches = rawMatches.map((m) => ({
          matchValue:
            typeof m.matchValue === 'string' ? m.matchValue.trim() : String(m.matchValue ?? '').trim(),
          alternativeIdentifiers: Array.isArray(m.alternativeIdentifiers)
            ? m.alternativeIdentifiers
                .map((x) => String(x ?? '').trim())
                .filter((x) => x.length > 0)
            : [],
          newHakmilikId:
            typeof m.newHakmilikId === 'string'
              ? m.newHakmilikId.trim()
              : String(m.newHakmilikId ?? '').trim(),
          evidence:
            typeof m.evidence === 'string' ? m.evidence.trim() : String(m.evidence ?? '').trim(),
        }));

        res.json({
          mode: 'crosscheck',
          fileId,
          fileName,
          documentSummary:
            typeof parsed.documentSummary === 'string' && parsed.documentSummary.trim()
              ? parsed.documentSummary.trim()
              : `Semakan silang selesai untuk ${fileName}.`,
          matches,
        });
        return;
      }

      // Mode 2: Standard multi-column row append extraction
      if (!Array.isArray(body.columns) || body.columns.length === 0 || body.columns.length > 40) {
        res.status(400).json({ error: 'Senarai lajur Google Sheet diperlukan (1 hingga 40 lajur).' });
        return;
      }

      const columns: ColumnSpec[] = body.columns
        .filter((col): col is ColumnSpec => Boolean(col && typeof (col as ColumnSpec).name === 'string'))
        .map((col) => ({
          name: col.name.trim(),
          description: typeof col.description === 'string' ? col.description.trim() : '',
          isSystem: Boolean(col.isSystem),
        }))
        .filter((col) => col.name.length > 0);

      if (columns.length === 0) {
        res.status(400).json({ error: 'Tiada nama lajur yang sah diberikan.' });
        return;
      }

      const extractableColumns = columns
        .map((col, idx) => ({ col, key: `col_${idx}` }))
        .filter((item) => !item.col.isSystem);

      if (extractableColumns.length === 0) {
        res.json({
          mode: 'append',
          engine,
          fileId,
          fileName,
          documentSummary: 'Tiada lajur pengekstrakan dikonfigurasi; hanya lajur sistem diisi.',
          rows: [{}],
        });
        return;
      }

      if (engine === 'local') {
        const localAppend = await extractAppendRowsFromPdfBuffer(pdfBuffer, fileName, columns);
        res.json({
          mode: 'append',
          engine: 'local',
          fileId,
          fileName,
          documentSummary: localAppend.documentSummary,
          rows: localAppend.rows,
        });
        return;
      }

      const ai = getGeminiClient();
      const base64Pdf = pdfBuffer.toString('base64');

      const rowProperties: Record<string, { type: Type; description: string }> = {};
      const fieldGuideLines: string[] = [];

      for (const item of extractableColumns) {
        const desc = item.col.description
          ? `${item.col.name} (${item.col.description})`
          : item.col.name;
        rowProperties[item.key] = {
          type: Type.STRING,
          description: `Nilai untuk lajur "${item.col.name}". ${item.col.description || ''}`.trim(),
        };
        fieldGuideLines.push(`- ${item.key}: "${desc}"`);
      }

      const promptText = [
        `Anda ialah pakar pengekstrakan data dokumen PDF rasmi (termasuk dokumen hakmilik tanah, surat rasmi, invois, resit, atau jadual imbasan).`,
        `Nama fail PDF: "${fileName}"`,
        ``,
        `Tugas anda ialah membaca keseluruhan dokumen PDF yang dilampirkan dan mengekstrak maklumat yang tepat bagi setiap medan berikut:`,
        ...fieldGuideLines,
        ``,
        customInstructions ? `Arahan tambahan daripada pengguna: ${customInstructions}` : '',
        ``,
        `Peraturan penting:`,
        `1. Hanya ekstrak maklumat yang benar-benar wujud dalam dokumen. Jika sesuatu medan tiada dalam dokumen, kembalikan rentetan kosong "". Jangan reka atau agak data.`,
        `2. Jika dokumen mempunyai satu rekod utama, kembalikan 1 item dalam senarai "rows".`,
        `3. Jika dokumen mengandungi jadual dengan beberapa baris rekod berbeza, kembalikan setiap baris dalam "rows".`,
        `4. Kekalkan ejaan nama, nombor hakmilik, nombor lot, dan amaun dengan tepat seperti dalam dokumen.`,
      ]
        .filter(Boolean)
        .join('\n');

      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: {
          parts: [
            {
              inlineData: {
                mimeType: 'application/pdf',
                data: base64Pdf,
              },
            },
            {
              text: promptText,
            },
          ],
        },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              documentSummary: {
                type: Type.STRING,
                description: 'Ringkasan ringkas kandungan dokumen PDF dalam 1 ayat Bahasa Melayu.',
              },
              rows: {
                type: Type.ARRAY,
                description: 'Senarai baris rekod yang diekstrak daripada dokumen.',
                items: {
                  type: Type.OBJECT,
                  properties: rowProperties,
                },
              },
            },
          },
        },
      });

      const rawText = (response.text ?? '{}').trim();
      let parsed: { documentSummary?: string; rows?: Array<Record<string, unknown>> } = {};
      try {
        parsed = JSON.parse(rawText) as {
          documentSummary?: string;
          rows?: Array<Record<string, unknown>>;
        };
      } catch {
        res.status(502).json({
          error: 'Jawapan model AI tidak berada dalam format JSON yang sah.',
        });
        return;
      }

      const rawRows = Array.isArray(parsed.rows) && parsed.rows.length > 0 ? parsed.rows : [{}];
      const mappedRows = rawRows.map((rowObj) => {
        const record: Record<string, string> = {};
        for (const item of extractableColumns) {
          const val = rowObj?.[item.key];
          record[item.col.name] = val === undefined || val === null ? '' : String(val).trim();
        }
        return record;
      });

      res.json({
        mode: 'append',
        fileId,
        fileName,
        documentSummary:
          typeof parsed.documentSummary === 'string' && parsed.documentSummary.trim()
            ? parsed.documentSummary.trim()
            : `Data berjaya diekstrak daripada ${fileName}.`,
        rows: mappedRows,
      });
    } catch (error: unknown) {
      console.error('PDF extraction error:', error);
      if (error instanceof ScannedPdfNoTextError) {
        res.status(422).json({
          error: error.message,
          code: 422,
        });
        return;
      }
      const parsedErr = parseGeminiApiError(error);
      if (parsedErr.status === 429 && parsedErr.retryAfterSeconds) {
        res.setHeader('Retry-After', String(parsedErr.retryAfterSeconds));
      }
      res.status(parsedErr.status).json({
        error: parsedErr.message,
        code: parsedErr.status,
        retryAfterSeconds: parsedErr.retryAfterSeconds,
        isDailyQuota: parsedErr.isDailyQuota,
      });
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    if (fs.existsSync(distDir)) {
      app.use(express.static(distDir));
      app.get('*', (_req: Request, res: Response) => {
        res.sendFile(path.join(distDir, 'index.html'));
      });
    }
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
