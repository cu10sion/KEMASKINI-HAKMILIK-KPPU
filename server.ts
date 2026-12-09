import express from 'express';
import type { Request, Response } from 'express';
import dotenv from 'dotenv';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';
import { GoogleGenAI, Type } from '@google/genai';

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
  fileId?: unknown;
  fileName?: unknown;
  columns?: unknown;
  customInstructions?: unknown;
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
    const fileId = typeof body.fileId === 'string' ? body.fileId.trim() : '';
    const fileName = typeof body.fileName === 'string' ? body.fileName.trim() : 'dokumen.pdf';
    const customInstructions =
      typeof body.customInstructions === 'string' ? body.customInstructions.trim() : '';

    if (!isValidDriveFileId(fileId)) {
      res.status(400).json({ error: 'ID fail Google Drive tidak sah.' });
      return;
    }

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

    try {
      // 1. Download PDF bytes from Google Drive using the caller's Bearer token
      const driveUrl = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media&supportsAllDrives=true`;
      const driveRes = await fetch(driveUrl, {
        headers: {
          Authorization: authHeader,
        },
      });

      if (driveRes.status === 401 || driveRes.status === 403) {
        res.status(driveRes.status).json({
          error: 'Sesi Google telah tamat tempoh atau tiada kebenaran membaca fail PDF ini.',
        });
        return;
      }

      if (!driveRes.ok) {
        const errText = await driveRes.text();
        res.status(driveRes.status).json({
          error: `Gagal memuat turun fail daripada Google Drive (${driveRes.status}): ${errText.slice(0, 200)}`,
        });
        return;
      }

      const contentLengthHeader = driveRes.headers.get('content-length');
      if (contentLengthHeader && Number(contentLengthHeader) > MAX_PDF_BYTES) {
        res.status(413).json({
          error: 'Saiz fail PDF melebihi had 20 MB untuk pemprosesan terus.',
        });
        return;
      }

      const arrayBuffer = await driveRes.arrayBuffer();
      if (arrayBuffer.byteLength === 0) {
        res.status(400).json({ error: 'Fail PDF yang dimuat turun kosong.' });
        return;
      }
      if (arrayBuffer.byteLength > MAX_PDF_BYTES) {
        res.status(413).json({
          error: 'Saiz fail PDF melebihi had 20 MB untuk pemprosesan terus.',
        });
        return;
      }

      const base64Pdf = Buffer.from(arrayBuffer).toString('base64');

      // 2. Build dynamic schema for non-system columns
      const extractableColumns = columns
        .map((col, idx) => ({ col, key: `col_${idx}` }))
        .filter((item) => !item.col.isSystem);

      if (extractableColumns.length === 0) {
        res.json({
          fileId,
          fileName,
          documentSummary: 'Tiada lajur pengekstrakan AI dikonfigurasi; hanya lajur sistem diisi.',
          rows: [{}],
        });
        return;
      }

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

      const ai = getGeminiClient();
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
        `2. Jika dokumen mempunyai satu rekod utama (contohnya satu geran hakmilik atau satu invois), kembalikan 1 item dalam senarai "rows".`,
        `3. Jika dokumen mengandungi jadual dengan beberapa baris rekod berbeza yang sepatutnya menjadi baris berasingan dalam Google Sheet, kembalikan setiap baris dalam "rows".`,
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
        fileId,
        fileName,
        documentSummary:
          typeof parsed.documentSummary === 'string' && parsed.documentSummary.trim()
            ? parsed.documentSummary.trim()
            : `Data berjaya diekstrak daripada ${fileName}.`,
        rows: mappedRows,
      });
    } catch (error: unknown) {
      const message =
        error instanceof Error ? error.message : 'Ralat pelayan semasa memproses dokumen PDF.';
      console.error('PDF extraction error:', error);
      res.status(500).json({ error: message });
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
