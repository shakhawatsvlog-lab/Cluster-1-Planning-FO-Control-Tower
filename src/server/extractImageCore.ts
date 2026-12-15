import { Buffer } from 'node:buffer';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';

export interface ExtractedSourcePoRecord {
  pgNumber: string;
  poNumber: string;
  color: string;
  qty: number;
}

export interface ExtractImageRequest {
  imageBase64: string;
  mimeType: string;
}

export interface ExtractImageResponse {
  sourceRecords: ExtractedSourcePoRecord[];
}

export class ExtractImageValidationError extends Error {
  status: number;
  constructor(message: string, status = 400) {
    super(message);
    this.name = 'ExtractImageValidationError';
    this.status = status;
  }
}

const ALLOWED_IMAGE_MIME_TYPES = new Set(['image/jpeg', 'image/png', 'image/webp']);
const MAX_IMAGE_BYTES = 10 * 1024 * 1024; // 10 MB

function normalizeMimeType(raw: string): string {
  const clean = raw.trim().toLowerCase().split(';')[0].trim();
  if (clean === 'image/jpg') return 'image/jpeg';
  return clean;
}

function hasValidImageSignature(bytes: Buffer, mimeType: string): boolean {
  if (bytes.length < 12) return false;
  if (mimeType === 'image/jpeg') {
    return bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
  }
  if (mimeType === 'image/png') {
    return (
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47 &&
      bytes[4] === 0x0d &&
      bytes[5] === 0x0a &&
      bytes[6] === 0x1a &&
      bytes[7] === 0x0a
    );
  }
  if (mimeType === 'image/webp') {
    return (
      bytes[0] === 0x52 &&
      bytes[1] === 0x49 &&
      bytes[2] === 0x46 &&
      bytes[3] === 0x46 &&
      bytes[8] === 0x57 &&
      bytes[9] === 0x45 &&
      bytes[10] === 0x42 &&
      bytes[11] === 0x50
    );
  }
  return false;
}

export function validateImageUploadPayload(input: {
  imageBase64?: unknown;
  mimeType?: unknown;
}): { cleanBase64: string; mimeType: string } {
  const rawInput = typeof input.imageBase64 === 'string' ? input.imageBase64.trim() : '';
  if (!rawInput) {
    throw new ExtractImageValidationError('Image payload (imageBase64) is required.', 400);
  }

  let detectedMimeFromDataUri = '';
  let rawBase64 = rawInput;
  if (rawInput.startsWith('data:')) {
    const commaIdx = rawInput.indexOf(',');
    if (commaIdx <= 5) {
      throw new ExtractImageValidationError('Invalid image data URI.', 400);
    }
    const header = rawInput.slice(5, commaIdx);
    detectedMimeFromDataUri = header.split(';')[0] || '';
    rawBase64 = rawInput.slice(commaIdx + 1).trim();
  }

  const rawMime =
    typeof input.mimeType === 'string' && input.mimeType.trim()
      ? input.mimeType
      : detectedMimeFromDataUri;
  const mimeType = normalizeMimeType(rawMime);

  if (!ALLOWED_IMAGE_MIME_TYPES.has(mimeType)) {
    throw new ExtractImageValidationError(
      'Unsupported image format. Please upload a JPG, PNG, or WebP photo.',
      400
    );
  }

  const compactBase64 = rawBase64.replace(/\s+/g, '');
  if (!compactBase64 || !/^[A-Za-z0-9+/=]+$/.test(compactBase64)) {
    throw new ExtractImageValidationError('Invalid base64 image data.', 400);
  }

  const estimatedBytes = Math.ceil((compactBase64.length * 3) / 4);
  if (estimatedBytes > MAX_IMAGE_BYTES) {
    throw new ExtractImageValidationError('Uploaded image exceeds the 10 MB size limit.', 413);
  }

  const buffer = Buffer.from(compactBase64, 'base64');
  if (buffer.length === 0) {
    throw new ExtractImageValidationError('Uploaded image is empty.', 400);
  }
  if (buffer.length > MAX_IMAGE_BYTES) {
    throw new ExtractImageValidationError('Uploaded image exceeds the 10 MB size limit.', 413);
  }

  if (!hasValidImageSignature(buffer, mimeType)) {
    throw new ExtractImageValidationError(
      'File contents do not match the declared JPG, PNG, or WebP image format.',
      400
    );
  }

  return {
    cleanBase64: compactBase64,
    mimeType,
  };
}

function parseOcrJson(rawText: string): Partial<ExtractImageResponse> | null {
  const trimmed = rawText.trim();
  if (!trimmed) return null;

  const candidates = [trimmed];
  const fenced = /```(?:json)?\s*([\s\S]*?)```/i.exec(trimmed);
  if (fenced?.[1]) {
    candidates.push(fenced[1].trim());
  }
  const firstBrace = trimmed.indexOf('{');
  const lastBrace = trimmed.lastIndexOf('}');
  if (firstBrace >= 0 && lastBrace > firstBrace) {
    candidates.push(trimmed.slice(firstBrace, lastBrace + 1));
  }

  for (const cand of candidates) {
    try {
      return JSON.parse(cand) as Partial<ExtractImageResponse>;
    } catch {
      // try next candidate
    }
  }
  return null;
}

export async function extractPoRecordsFromImageCore(
  req: { imageBase64?: unknown; mimeType?: unknown },
  runtime: { geminiApiKey: string }
): Promise<ExtractImageResponse> {
  const { cleanBase64, mimeType } = validateImageUploadPayload(req);

  const apiKey = (runtime.geminiApiKey || '').trim();
  if (!apiKey) {
    throw new ExtractImageValidationError(
      'GEMINI_API_KEY is not configured on the server. Set GEMINI_API_KEY in Settings > Secrets to enable AI photo OCR.',
      503
    );
  }

  const ai = new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });

  const prompt = [
    'Read this apparel manufacturing PO allocation slip, factory table, or shipping list image carefully.',
    'Extract every PO allocation row into structured JSON inside `sourceRecords`.',
    'Rules:',
    '1. `pgNumber`: Extract the PG# value (for example "PG#36280" or "36280"). If a PG# appears once in a section header above multiple PO rows, apply that PG# to each row below it. Return "" if not visible.',
    '2. `poNumber`: Extract the exact Purchase Order / PO number as a STRING and PRESERVE ALL LEADING ZEROS exactly as printed (for example "0021548218" must stay "0021548218", never strip leading zeros).',
    '3. `color`: Extract garment color name/code if shown (e.g., "BLACK", "NAVY BLAZER", "RED"), or "" if not listed.',
    '4. `qty`: Extract numeric integer quantity (pcs). Strip commas. Return 0 if missing or illegible.',
    '5. Never invent fake rows. Only return rows clearly visible in the image.',
  ].join('\n');

  const responseSchema = {
    type: Type.OBJECT,
    properties: {
      sourceRecords: {
        type: Type.ARRAY,
        items: {
          type: Type.OBJECT,
          properties: {
            pgNumber: {
              type: Type.STRING,
              description: 'PG number (e.g. PG#36280 or 36280), or empty string if absent.',
            },
            poNumber: {
              type: Type.STRING,
              description: 'Exact PO number string preserving all leading zeros (e.g. 0021548218).',
            },
            color: {
              type: Type.STRING,
              description: 'Garment color name or code, or empty string if absent.',
            },
            qty: {
              type: Type.NUMBER,
              description: 'Numeric piece quantity (integer), or 0 if not shown.',
            },
          },
          required: ['pgNumber', 'poNumber', 'color', 'qty'],
        },
      },
    },
    required: ['sourceRecords'],
  };

  let response: Awaited<ReturnType<typeof ai.models.generateContent>> | null = null;
  let lastError: unknown = null;

  for (let attempt = 0; attempt < 2; attempt++) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 28_000);
    try {
      response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: [
          {
            role: 'user',
            parts: [
              { text: prompt },
              {
                inlineData: {
                  mimeType,
                  data: cleanBase64,
                },
              },
            ],
          },
        ],
        config: {
          abortSignal: controller.signal,
          thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
          responseMimeType: 'application/json',
          responseSchema,
        },
      });
      clearTimeout(timer);
      break;
    } catch (err) {
      clearTimeout(timer);
      lastError = err;
      const errText = err instanceof Error ? err.message : String(err);
      const isTransient =
        /\b(503|502|504|unavailable|high demand|overloaded|timed?\s*out|abort)\b/i.test(errText) ||
        (err instanceof Error && err.name === 'AbortError');
      if (!isTransient || attempt >= 1) {
        let parsedMsg = errText;
        try {
          const jsonErr = JSON.parse(errText) as { error?: { message?: string } };
          if (jsonErr?.error?.message) parsedMsg = jsonErr.error.message;
        } catch {
          // keep raw errText
        }
        throw new Error(parsedMsg);
      }
      await new Promise((resolve) => setTimeout(resolve, 400));
    }
  }

  const rawText = (response?.text ?? '').trim();
  if (!rawText) {
    if (lastError instanceof Error) throw lastError;
    throw new Error('Gemini OCR did not return a readable response.');
  }

  const parsed = parseOcrJson(rawText);
  if (!parsed || !Array.isArray(parsed.sourceRecords)) {
    return { sourceRecords: [] };
  }

  const sanitized: ExtractedSourcePoRecord[] = [];
  for (const item of parsed.sourceRecords.slice(0, 500)) {
    if (!item || typeof item !== 'object') continue;
    const rawPg = typeof item.pgNumber === 'string' ? item.pgNumber.trim().slice(0, 60) : '';
    const rawPo = typeof item.poNumber === 'string' ? item.poNumber.trim().slice(0, 60) : '';
    const rawColor = typeof item.color === 'string' ? item.color.trim().slice(0, 80) : '';
    const numQty =
      typeof item.qty === 'number' && Number.isFinite(item.qty) && item.qty >= 0
        ? Math.round(item.qty)
        : 0;
    if (!rawPg && !rawPo) continue;
    sanitized.push({
      pgNumber: rawPg,
      poNumber: rawPo,
      color: rawColor,
      qty: numQty,
    });
  }

  return { sourceRecords: sanitized };
}

export interface ExtractedDcSizeCell {
  size: string;
  qty: number;
}

export interface ExtractedDcSlipRow {
  factoryName: string;
  pgNumber: string;
  date: string;
  dcNumber: string;
  cells: ExtractedDcSizeCell[];
  confidence: 'high' | 'medium' | 'low';
  needsReview: boolean;
  uncertainReason: string;
}

export interface ExtractDcImageResponse {
  factoryName: string;
  pgNumber: string;
  yearHint: string;
  sizeHeadings: string[];
  rows: ExtractedDcSlipRow[];
}

function parseDcOcrJson(rawText: string): Partial<ExtractDcImageResponse> | null {
  const trimmed = rawText.trim();
  if (!trimmed) return null;
  const candidates = [trimmed];
  const fenced = /```(?:json)?\s*([\s\S]*?)```/i.exec(trimmed);
  if (fenced?.[1]) {
    candidates.push(fenced[1].trim());
  }
  const firstBrace = trimmed.indexOf('{');
  const lastBrace = trimmed.lastIndexOf('}');
  if (firstBrace >= 0 && lastBrace > firstBrace) {
    candidates.push(trimmed.slice(firstBrace, lastBrace + 1));
  }
  for (const cand of candidates) {
    try {
      return JSON.parse(cand) as Partial<ExtractDcImageResponse>;
    } catch {
      // try next candidate
    }
  }
  return null;
}

export async function extractDcReconciliationFromImageCore(
  req: { imageBase64?: unknown; mimeType?: unknown },
  runtime: { geminiApiKey: string }
): Promise<ExtractDcImageResponse> {
  const { cleanBase64, mimeType } = validateImageUploadPayload(req);

  const apiKey = (runtime.geminiApiKey || '').trim();
  if (!apiKey) {
    throw new ExtractImageValidationError(
      'GEMINI_API_KEY is not configured on the server. Set GEMINI_API_KEY in Settings > Secrets to enable AI photo OCR.',
      503
    );
  }

  const ai = new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });

  const prompt = [
    'Read this apparel factory production summary / DC# register / cutting-sewing slip screenshot carefully.',
    'Extract Factory name, PG#, Date, DC#, and every size-wise integer quantity independently.',
    'Rules:',
    '1. `factoryName` & `pgNumber`: Extract the sheet-level Factory (e.g. "ALEX 9") and PG# (e.g. "PG#36635" or "36635"). Also populate per-row `factoryName` and `pgNumber` when rows belong to different sections or inherit from the section header above them.',
    '2. `yearHint`: Extract a 4-digit year if visible anywhere in the image (e.g. "2026"), or "" if absent.',
    '3. `sizeHeadings`: List every garment size column heading exactly as written in order (for example ["XS-S", "M-L", "XL-XXL"] or ["S", "M", "L", "XL"]). Do NOT include "Total" as a size.',
    '4. `dcNumber`: Preserve exact DC# characters and leading zeros (e.g. "#0031" or "0031").',
    '5. `date`: Extract the date text exactly as shown (e.g. "20-Oct", "20/10/2026", "2026-10-20"). If a date cell is merged above multiple DC# rows, repeat it for those rows.',
    '6. `cells`: For each row, return { "size": "<exact heading>", "qty": <integer> } for every size column.',
    '7. `confidence` and `needsReview`: Mark `confidence` as "low" or "medium" and `needsReview: true` with a short `uncertainReason` whenever any DC#, date, or quantity is blurry, handwritten ambiguously, clipped, or overwritten. Never guess silently.',
  ].join('\n');

  const responseSchema = {
    type: 'object',
    properties: {
      factoryName: { type: 'string', description: 'Primary factory name if shown, or empty string.' },
      pgNumber: { type: 'string', description: 'Primary PG# if shown, or empty string.' },
      yearHint: { type: 'string', description: '4-digit year if visible anywhere in image, else "".' },
      sizeHeadings: {
        type: 'array',
        items: { type: 'string' },
        description: 'Ordered garment size column headings detected in the table.',
      },
      rows: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            factoryName: { type: 'string' },
            pgNumber: { type: 'string' },
            date: { type: 'string' },
            dcNumber: { type: 'string' },
            cells: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  size: { type: 'string' },
                  qty: { type: 'integer' },
                },
                required: ['size', 'qty'],
              },
            },
            confidence: {
              type: 'string',
              enum: ['high', 'medium', 'low'],
            },
            needsReview: { type: 'boolean' },
            uncertainReason: { type: 'string' },
          },
          required: ['factoryName', 'pgNumber', 'date', 'dcNumber', 'cells', 'confidence', 'needsReview', 'uncertainReason'],
        },
      },
    },
    required: ['factoryName', 'pgNumber', 'yearHint', 'sizeHeadings', 'rows'],
  };

  let rawText = '';
  let lastError: unknown = null;

  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const interaction = await ai.interactions.create({
        model: 'gemini-4-hydrogen',
        input: [
          {
            type: 'image',
            mime_type: mimeType,
            data: cleanBase64,
          },
          {
            type: 'text',
            text: prompt,
          },
        ],
        generation_config: {
          thinking_level: 'low',
        },
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: responseSchema,
        },
        store: false,
      });
      rawText = (interaction.output_text ?? '').trim();
      break;
    } catch (err) {
      lastError = err;
      const errText = err instanceof Error ? err.message : String(err);
      const isTransient = /\b(503|502|504|unavailable|high demand|overloaded|timed?\s*out|abort)\b/i.test(errText);
      if (!isTransient || attempt >= 1) {
        let parsedMsg = errText;
        try {
          const jsonErr = JSON.parse(errText) as { error?: { message?: string } };
          if (jsonErr?.error?.message) parsedMsg = jsonErr.error.message;
        } catch {
          // keep raw errText
        }
        throw new Error(parsedMsg);
      }
      await new Promise((resolve) => setTimeout(resolve, 400));
    }
  }

  if (!rawText) {
    if (lastError instanceof Error) throw lastError;
    throw new Error('Gemini OCR did not return a readable response.');
  }

  const parsed = parseDcOcrJson(rawText);
  if (!parsed || !Array.isArray(parsed.rows)) {
    return {
      factoryName: '',
      pgNumber: '',
      yearHint: '',
      sizeHeadings: [],
      rows: [],
    };
  }

  const topFactory = typeof parsed.factoryName === 'string' ? parsed.factoryName.trim().slice(0, 60) : '';
  const topPg = typeof parsed.pgNumber === 'string' ? parsed.pgNumber.trim().slice(0, 60) : '';
  const yearHint =
    typeof parsed.yearHint === 'string' && /^\d{4}$/.test(parsed.yearHint.trim())
      ? parsed.yearHint.trim()
      : '';

  const sizeHeadings = Array.isArray(parsed.sizeHeadings)
    ? parsed.sizeHeadings
        .map((s) => (typeof s === 'string' ? s.trim().toUpperCase().slice(0, 24) : ''))
        .filter(Boolean)
    : [];
  const headingSet = new Set(sizeHeadings);

  const sanitizedRows: ExtractedDcSlipRow[] = [];
  for (const item of parsed.rows.slice(0, 400)) {
    if (!item || typeof item !== 'object') continue;
    const dcNumber = typeof item.dcNumber === 'string' ? item.dcNumber.trim().slice(0, 60) : '';
    const date = typeof item.date === 'string' ? item.date.trim().slice(0, 40) : '';
    const rowFactory =
      (typeof item.factoryName === 'string' ? item.factoryName.trim().slice(0, 60) : '') || topFactory;
    const rowPg =
      (typeof item.pgNumber === 'string' ? item.pgNumber.trim().slice(0, 60) : '') || topPg;

    const cells: ExtractedDcSizeCell[] = [];
    if (Array.isArray(item.cells)) {
      for (const cell of item.cells.slice(0, 40)) {
        if (!cell || typeof cell !== 'object') continue;
        const size = typeof cell.size === 'string' ? cell.size.trim().toUpperCase().slice(0, 24) : '';
        if (!size) continue;
        const qty =
          typeof cell.qty === 'number' && Number.isFinite(cell.qty) && cell.qty >= 0
            ? Math.round(cell.qty)
            : 0;
        cells.push({ size, qty });
        if (!headingSet.has(size)) {
          headingSet.add(size);
          sizeHeadings.push(size);
        }
      }
    }

    if (!dcNumber && cells.length === 0) continue;

    const confRaw = typeof item.confidence === 'string' ? item.confidence.toLowerCase() : 'medium';
    const confidence: 'high' | 'medium' | 'low' =
      confRaw === 'high' || confRaw === 'low' ? confRaw : 'medium';
    const needsReview = Boolean(item.needsReview) || confidence === 'low' || !dcNumber;
    const uncertainReason =
      typeof item.uncertainReason === 'string' ? item.uncertainReason.trim().slice(0, 160) : '';

    sanitizedRows.push({
      factoryName: rowFactory,
      pgNumber: rowPg,
      date,
      dcNumber,
      cells,
      confidence,
      needsReview,
      uncertainReason,
    });
  }

  return {
    factoryName: topFactory,
    pgNumber: topPg,
    yearHint,
    sizeHeadings,
    rows: sanitizedRows,
  };
}

