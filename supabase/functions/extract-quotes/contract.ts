// F-014 frozen contract of POST /functions/v1/extract-quotes (spec decisions 4 and 5). The pane keeps a copy of the limits and a parity test.
//
// Usage cap (plan step 1): one slot per request through db.analyzeTake(sha256Hex("extract:" + oid), cap, global). The per-user key is separate from
// analyze's (distinct hash), so the per-user caps are independent. The GLOBAL part of an_take is NOT separable without a migration: it sums every row
// of analyze_usage for today, so extract slots also count toward analyze's global cap (1,500) and vice versa. extract-quotes passes
// a global of 1,000,000 (never the blocker); the reverse effect (extract usage eating analyze's global allowance) remains, so the per-user extract
// cap is clamped to 1,000 (MAX_DAILY_CAP): one user can never use more than two thirds of analyze's 1,500 global cap. No migration (pilot-acceptable).
export const MAX_RAW = 9 * 1024 * 1024; // bytes, checked before parsing (413)
export const MAX_FILES = 3;
export const MAX_FILE_BYTES = 4 * 1024 * 1024; // decoded, per file
export const MAX_FILES_BASE64 = 8 * 1024 * 1024; // characters, all files together
export const MAX_ROWS = 60;
export const LIMITS = { subject: 200, fromName: 100, fromDomain: 253, body: 12000, fileName: 255 } as const;
export const MIME_TYPES = ["application/pdf", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"] as const;
export const CONFIDENCE = ["alta", "media", "baixa"] as const;
export const VAT = ["sim", "não", "desconhecido"] as const;
export const DEFAULT_DAILY_CAP = 100;
export const MAX_DAILY_CAP = 1_000; // above this (or invalid) EXTRACT_DAILY_CAP_PER_USER falls back to DEFAULT_DAILY_CAP
export const TIMEOUT_MS = 90_000;
export const MAX_OUTPUT_TOKENS = 16000; // 60 rows are about 6k tokens plus reasoning
/** The input_file filename is built server-side: sanitised base cut to this length plus .pdf or .xlsx from the MIME. */
export const FILENAME_BASE_MAX = 110;
/** Field length caps after validation (spec decision 6). */
export const TEXT_CAPS = { item: 300, conditions: 500, other: 200 } as const;

/** Error codes (same as analyze-message, plus not_allowed and payload_too_large). Status per code is fixed in the handler. */
export const ERROR_CODES = {
  unauthorized: 401,
  not_allowed: 403,
  method_not_allowed: 405,
  payload_too_large: 413,
  payload_invalid: 422,
  cap_reached: 429,
  server_error: 500, // 503 when the JWKS or the database is unavailable
  ai_output_invalid: 502,
  disabled: 503,
  ai_not_configured: 503,
  ai_unavailable: 503, // plus retryable and why: http_<n> | timeout | network
} as const;

export type Confidence = (typeof CONFIDENCE)[number];
export type Vat = (typeof VAT)[number];
export type QuoteFile = { name: string; mime: (typeof MIME_TYPES)[number]; dataBase64: string };
export type ExtractRequest = { subject: string; fromName: string; fromDomain: string; receivedDate: string; body: string; files: QuoteFile[] };
export type QuoteRow = {
  receivedDate: string; source: string; coordinator: string | null; supplier: string | null; supplierContact: string | null; reference: string | null;
  item: string | null; quantity: number | null; unit: string | null; unitPrice: number | null; lineTotal: number | null; currency: string | null;
  vatIncluded: Vat; deliveryTime: string | null; validity: string | null; conditions: string | null; confidence: Confidence;
};
/** truncated: the model returned more than MAX_ROWS rows and the rest were cut. dropped: rows removed because a string contained "<" or ">". Both 0/false when isSupplierQuote is false. */
export type ExtractResponse = { ok: true; isSupplierQuote: boolean; confidence: Confidence | null; rows: QuoteRow[]; truncated: boolean; dropped: number };
