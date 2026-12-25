import 'dotenv/config';
import express from 'express';
import type { Request, Response } from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const ALLOWED_MIME_TYPES = new Set([
  'image/jpeg',
  'image/jpg',
  'image/png',
  'image/webp',
  'image/gif',
]);

const MAX_BASE64_LENGTH = 16 * 1024 * 1024; // ~12MB decoded image
const GLOSSY_SERIES_REGEX = /class\s*tone|nano\s*series/i;

const ORDER_EXTRACTION_SCHEMA = {
  type: 'object',
  properties: {
    clientName: {
      type: 'string',
      description:
        'Customer, buyer, party, or bill-to company name shown on the order copy. Empty string if not found.',
    },
    date: {
      type: 'string',
      description:
        'Order date normalized to YYYY-MM-DD format. Empty string if not found or unreadable.',
    },
    oldInvoiceDue: {
      type: 'number',
      description:
        'Previous/old invoice due or opening balance amount if explicitly listed. Use 0 if absent.',
    },
    oldOtherAmountDue: {
      type: 'number',
      description:
        'Previous/old other or CN amount due if explicitly listed. Use 0 if absent.',
    },
    chequeAdvanceAmount: {
      type: 'number',
      description:
        'Cheque advance or bill advance amount received if explicitly listed. Use 0 if absent.',
    },
    otherAdvanceAmount: {
      type: 'number',
      description:
        'Other/cash advance amount received if explicitly listed. Use 0 if absent.',
    },
    notes: {
      type: 'string',
      description:
        'Brief note about anything ambiguous, missing, or converted (e.g., if rates were not printed or size was approximated). Empty string if everything is clear.',
    },
    items: {
      type: 'array',
      description: 'All line items listed in the order copy.',
      items: {
        type: 'object',
        properties: {
          designName: {
            type: 'string',
            description:
              'Tile or marble design/product name. Match an existing designName from the provided database if it refers to the same design (ignoring case/minor formatting); otherwise return the exact name printed on the order copy.',
          },
          quality: {
            type: 'string',
            enum: ['PRE', 'STD', 'COM'],
            description:
              'Product grade/quality mapped strictly to PRE (Premium/First/1st), STD (Standard/Second/2nd), or COM (Commercial/Economy). Default to PRE if not specified.',
          },
          surface: {
            type: 'string',
            description:
              'Surface finish (e.g., Glossy, Polished, Matt, Satin, High Gloss, Carving, Sugar). IMPORTANT: CLASSTONE and NANOSERIES are both "Glossy". Match an existing surface from the provided database when equivalent; otherwise return the printed value or empty string if absent.',
          },
          bodyType: {
            type: 'string',
            description:
              'Body type (e.g., Full Body, Color Body, GVT/PGVT, Ceramic, Porcelain). Match an existing bodyType from the provided database when equivalent; otherwise return the printed value or empty string if absent.',
          },
          size: {
            type: 'string',
            description:
              'Tile dimensions as printed (e.g., 600x1200, 800x1600, 600x600). Empty string if not shown.',
          },
          thickness: {
            type: 'string',
            description:
              'Thickness as printed (e.g., 9mm, 15mm). Empty string if not shown.',
          },
          matchedSpecId: {
            type: 'string',
            description:
              'ID of the matching specification from the provided database specifications list based on size (and thickness if available). Empty string if no specification matches.',
          },
          noOfBoxes: {
            type: 'number',
            description:
              'Number of boxes/cases ordered. If only total pieces or sq.ft is listed without boxes, extract 0 and explain in notes.',
          },
          billRateSqFt: {
            type: 'number',
            description:
              'Bill rate per sq.ft. If the order copy shows only a single Rate/SqFt column, put that number here. Use 0 if no rate is printed.',
          },
          sellRateSqFt: {
            type: 'number',
            description:
              'Sell/net/actual rate per sq.ft. If only a single Rate/SqFt column is printed, match billRateSqFt. Use 0 if no rate is printed.',
          },
        },
        required: [
          'designName',
          'quality',
          'surface',
          'bodyType',
          'size',
          'thickness',
          'matchedSpecId',
          'noOfBoxes',
          'billRateSqFt',
          'sellRateSqFt',
        ],
      },
    },
  },
  required: [
    'clientName',
    'date',
    'oldInvoiceDue',
    'oldOtherAmountDue',
    'chequeAdvanceAmount',
    'otherAdvanceAmount',
    'notes',
    'items',
  ],
};

interface DatabaseContext {
  designNames?: unknown;
  surfaces?: unknown;
  bodyTypes?: unknown;
  specifications?: unknown;
}

function sanitizeStringList(val: unknown): string[] {
  if (!Array.isArray(val)) return [];
  return val
    .filter((item): item is string => typeof item === 'string')
    .map((s) => s.trim())
    .filter(Boolean)
    .slice(0, 500);
}

function sanitizeSpecs(val: unknown): Array<{ id: string; size: string; thickness: string; sqFtPerBox: number }> {
  if (!Array.isArray(val)) return [];
  return val
    .filter((item): item is Record<string, unknown> => typeof item === 'object' && item !== null)
    .map((s) => ({
      id: typeof s.id === 'string' ? s.id : '',
      size: typeof s.size === 'string' ? s.size : '',
      thickness: typeof s.thickness === 'string' ? s.thickness : '',
      sqFtPerBox: typeof s.sqFtPerBox === 'number' && Number.isFinite(s.sqFtPerBox) ? s.sqFtPerBox : 0,
    }))
    .filter((s) => s.id && s.size)
    .slice(0, 200);
}

function normalizeQuality(raw: unknown): 'PRE' | 'STD' | 'COM' {
  const s = typeof raw === 'string' ? raw.trim().toUpperCase() : '';
  if (s === 'STD' || s.startsWith('STAND') || s === '2ND' || s === 'SECOND') return 'STD';
  if (s === 'COM' || s.startsWith('COMM') || s.startsWith('ECON')) return 'COM';
  return 'PRE';
}

function findGlossyMatch(surfaces: string[]): string {
  const exact = surfaces.find((s) => s.trim().toLowerCase() === 'glossy');
  return exact ?? 'Glossy';
}

function normalizeSurface(
  rawSurface: unknown,
  rawBodyType: unknown,
  rawDesignName: unknown,
  surfaces: string[]
): string {
  const surface = typeof rawSurface === 'string' ? rawSurface.trim() : '';
  const bodyType = typeof rawBodyType === 'string' ? rawBodyType.trim() : '';
  const designName = typeof rawDesignName === 'string' ? rawDesignName.trim() : '';

  if (GLOSSY_SERIES_REGEX.test(surface)) {
    return findGlossyMatch(surfaces);
  }
  if (!surface && (GLOSSY_SERIES_REGEX.test(bodyType) || GLOSSY_SERIES_REGEX.test(designName))) {
    return findGlossyMatch(surfaces);
  }
  return surface;
}

function toFiniteNumber(raw: unknown): number {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  if (typeof raw === 'string') {
    const cleaned = raw.replace(/[^0-9.-]/g, '');
    const parsed = parseFloat(cleaned);
    return Number.isFinite(parsed) ? parsed : 0;
  }
  return 0;
}

function getErrorInfo(err: unknown): { status: number; message: string } {
  const e = err as { status?: number; code?: number; message?: string; name?: string };
  const rawMessage = typeof e?.message === 'string' ? e.message : 'Unexpected server error.';
  const status = typeof e?.status === 'number' ? e.status : typeof e?.code === 'number' ? e.code : 500;

  if (e?.name === 'AbortError' || rawMessage.toLowerCase().includes('timeout') || rawMessage.toLowerCase().includes('aborted')) {
    return {
      status: 504,
      message: 'Reading the order copy timed out. Please try again with a clearer or smaller image.',
    };
  }
  if (status === 403 || rawMessage.includes('PERMISSION_DENIED') || rawMessage.includes('API_KEY_INVALID')) {
    return {
      status: 403,
      message: 'API key is missing or invalid. Please check your key in Settings > Secrets.',
    };
  }
  if (status === 429 || rawMessage.includes('RESOURCE_EXHAUSTED')) {
    return {
      status: 429,
      message: 'Rate limit or quota reached. Please try again shortly.',
    };
  }
  if (status === 503) {
    return {
      status: 503,
      message: 'The scanning service is temporarily busy. Please try again in a few seconds.',
    };
  }
  if (status === 404 || rawMessage.includes('NOT_FOUND')) {
    return {
      status: 502,
      message: 'The document extraction model is currently unavailable. Please try again.',
    };
  }
  return {
    status: status >= 400 && status < 600 ? status : 500,
    message: rawMessage,
  };
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '15mb' }));

  app.post('/api/extract-order', async (req: Request, res: Response) => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        res.status(503).json({
          error: 'GEMINI_API_KEY is not configured on the server. Please add it in Settings > Secrets.',
        });
        return;
      }

      const body = req.body as {
        imageBase64?: unknown;
        mimeType?: unknown;
        database?: DatabaseContext;
      };

      const rawBase64 = typeof body?.imageBase64 === 'string' ? body.imageBase64.trim() : '';
      const rawMime = typeof body?.mimeType === 'string' ? body.mimeType.trim().toLowerCase() : '';
      const normalizedMime = rawMime === 'image/jpg' ? 'image/jpeg' : rawMime;

      if (!rawBase64) {
        res.status(400).json({ error: 'Please upload an order copy image.' });
        return;
      }
      if (!ALLOWED_MIME_TYPES.has(normalizedMime)) {
        res.status(400).json({
          error: 'Unsupported image format. Please upload a JPG, PNG, WebP, or GIF image.',
        });
        return;
      }
      if (rawBase64.length > MAX_BASE64_LENGTH) {
        res.status(413).json({
          error: 'Image file is too large. Please upload an image under 10 MB.',
        });
        return;
      }

      const base64Data = rawBase64.includes(',') ? rawBase64.split(',').pop() || '' : rawBase64;
      const designNames = sanitizeStringList(body?.database?.designNames);
      const surfaces = sanitizeStringList(body?.database?.surfaces);
      const bodyTypes = sanitizeStringList(body?.database?.bodyTypes);
      const specifications = sanitizeSpecs(body?.database?.specifications);

      const dbContextText = [
        'Existing database entries to match against when equivalent:',
        `- designNames: ${JSON.stringify(designNames)}`,
        `- surfaces: ${JSON.stringify(surfaces)}`,
        `- bodyTypes: ${JSON.stringify(bodyTypes)}`,
        `- specifications: ${JSON.stringify(specifications)}`,
      ].join('\n');

      const systemInstruction =
        'You are an accurate data extraction engine for marble and ceramic tile order copies generated by standalone billing/ERP software. ' +
        'Extract all header details and line items exactly as printed in the image. Never invent items or numbers that are not present in the image. ' +
        'Rules:\n' +
        '1. Match designName, surface, and bodyType to an existing database entry if it refers to the same value (ignoring case, extra spaces, hyphens, or abbreviations like "PGVT"/"GVT"). If no match exists, return the exact cleaned text printed on the order copy.\n' +
        '2. Surface mapping rule: CLASSTONE and NANOSERIES (including spacing variations like "CLASS TONE" or "NANO SERIES") are ALWAYS "Glossy" surface type. Set surface to "Glossy" (matching an existing "Glossy" database entry if present).\n' +
        '3. Match matchedSpecId strictly by tile size (e.g., 600x1200, 60x120cm, 2x4ft -> compare dimensions carefully) and thickness when shown. Return empty string if no spec matches.\n' +
        '4. Map quality/grade to PRE (Premium, 1st, P, PRE, First), STD (Standard, 2nd, S, STD, Second), or COM (Commercial, Economy, C, COM). Default to PRE if not shown.\n' +
        '5. Parse numbers cleanly without commas or currency symbols (₹, Rs., INR). If only one rate per sq.ft is shown, assign it to both billRateSqFt and sellRateSqFt. If rates are per box or per sq.meter, convert carefully only if conversion factor is printed on the order copy, and mention any conversion in notes.\n' +
        '6. Convert order date to YYYY-MM-DD (assume DD/MM/YYYY format for Indian billing dates when ambiguous, e.g., 05/06/2026 -> 2026-06-05).';

      // Use gemini-3.5-flash-lite with minimal thinking first for fast, reliable OCR extraction,
      // falling back to gemini-helium only on transient errors/timeouts.
      const modelCandidates: Array<{ model: string; timeoutMs: number }> = [
        { model: 'gemini-3.5-flash-lite', timeoutMs: 25000 },
        { model: 'gemini-helium', timeoutMs: 20000 },
      ];

      let interaction;
      let lastError: unknown;

      for (const candidate of modelCandidates) {
        const ai = new GoogleGenAI({
          apiKey,
          httpOptions: {
            headers: { 'User-Agent': 'aistudio-build' },
            timeout: candidate.timeoutMs,
          },
        });

        try {
          interaction = await ai.interactions.create({
            model: candidate.model,
            generation_config: { thinking_level: 'minimal' },
            system_instruction: systemInstruction,
            input: [
              {
                type: 'image',
                mime_type: normalizedMime,
                data: base64Data,
              },
              {
                type: 'text',
                text: `Extract the order details from this order copy image into the requested JSON structure.\n\n${dbContextText}`,
              },
            ],
            response_format: {
              type: 'text',
              mime_type: 'application/json',
              schema: ORDER_EXTRACTION_SCHEMA,
            },
            store: false,
          });
          lastError = undefined;
          break;
        } catch (err) {
          lastError = err;
          const { status } = getErrorInfo(err);
          const isTransient = status === 429 || status === 500 || status === 502 || status === 503 || status === 504;
          if (!isTransient) {
            break;
          }
          console.warn(`Order extraction with ${candidate.model} failed (HTTP ${status}), trying fallback...`);
        }
      }

      if (lastError || !interaction) {
        throw lastError || new Error('No response from extraction model.');
      }

      const rawText = (interaction.output_text ?? '').trim();
      if (!rawText) {
        res.status(422).json({
          error: 'Could not read order details from this image. Please try a clearer, higher-resolution screenshot or photo.',
        });
        return;
      }

      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawText) as Record<string, unknown>;
      } catch {
        const jsonMatch = rawText.match(/\{[\s\S]*\}/);
        if (!jsonMatch) {
          res.status(422).json({
            error: 'Received an unreadable extraction result. Please try uploading a clearer image.',
          });
          return;
        }
        parsed = JSON.parse(jsonMatch[0]) as Record<string, unknown>;
      }

      const rawItems = Array.isArray(parsed.items) ? parsed.items : [];
      const items = rawItems
        .filter((item): item is Record<string, unknown> => typeof item === 'object' && item !== null)
        .map((item) => {
          const designName = typeof item.designName === 'string' ? item.designName.trim() : '';
          const bodyType = typeof item.bodyType === 'string' ? item.bodyType.trim() : '';
          const surface = normalizeSurface(item.surface, bodyType, designName, surfaces);
          return {
            designName,
            quality: normalizeQuality(item.quality),
            surface,
            bodyType,
            size: typeof item.size === 'string' ? item.size.trim() : '',
            thickness: typeof item.thickness === 'string' ? item.thickness.trim() : '',
            matchedSpecId: typeof item.matchedSpecId === 'string' ? item.matchedSpecId.trim() : '',
            noOfBoxes: Math.max(0, toFiniteNumber(item.noOfBoxes)),
            billRateSqFt: Math.max(0, toFiniteNumber(item.billRateSqFt)),
            sellRateSqFt: Math.max(0, toFiniteNumber(item.sellRateSqFt)),
          };
        })
        .filter((item) => item.designName || item.noOfBoxes > 0 || item.size);

      res.json({
        clientName: typeof parsed.clientName === 'string' ? parsed.clientName.trim() : '',
        date: typeof parsed.date === 'string' ? parsed.date.trim() : '',
        oldInvoiceDue: Math.max(0, toFiniteNumber(parsed.oldInvoiceDue)),
        oldOtherAmountDue: Math.max(0, toFiniteNumber(parsed.oldOtherAmountDue)),
        chequeAdvanceAmount: Math.max(0, toFiniteNumber(parsed.chequeAdvanceAmount)),
        otherAdvanceAmount: Math.max(0, toFiniteNumber(parsed.otherAdvanceAmount)),
        notes: typeof parsed.notes === 'string' ? parsed.notes.trim() : '',
        items,
      });
    } catch (err) {
      console.error('Order extraction error:', err);
      const { status, message } = getErrorInfo(err);
      res.status(status).json({ error: message });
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
    const distPath = path.join(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req: Request, res: Response) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  const port = Number(process.env.PORT) || 3000;
  app.listen(port, '0.0.0.0', () => {
    console.log(`Server listening on http://localhost:${port}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
