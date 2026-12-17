import { hasLink, singleOutputText, stripMarkers } from "../_shared/ai.ts";
import {
  CONFIDENCE, type Confidence, type ExtractRequest, FILENAME_BASE_MAX, LIMITS, MAX_FILE_BYTES, MAX_FILES, MAX_FILES_BASE64, MAX_ROWS, MIME_TYPES, type QuoteFile, type QuoteRow, TEXT_CAPS, VAT, type Vat,
} from "./contract.ts";
import { ROW_KEYS } from "./schema.ts";

const isObj = (x: unknown): x is Record<string, unknown> => typeof x === "object" && x !== null && !Array.isArray(x);
const sameKeys = (o: Record<string, unknown>, keys: readonly string[]) => Object.keys(o).length === keys.length && keys.every((k) => Object.hasOwn(o, k));

function validDate(s: string): boolean {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(`${s}T00:00:00Z`);
  return !Number.isNaN(d.getTime()) && d.toISOString().startsWith(s);
}

/** Decoded size of a base64 string, or null when it is not strict base64 (data: URLs and whitespace fail here). */
function decodedBytes(b: string): number | null {
  if (b === "" || b.length % 4 !== 0 || !/^[A-Za-z0-9+/]+={0,2}$/.test(b)) return null;
  return (b.length / 4) * 3 - (b.endsWith("==") ? 2 : b.endsWith("=") ? 1 : 0);
}

/** Strict request validation (AC-12). Returns null when invalid; never echoes input. Lengths are UTF-16 units, like the pane. */
export function parseRequest(raw: unknown): ExtractRequest | null {
  if (!isObj(raw) || !sameKeys(raw, ["subject", "fromName", "fromDomain", "receivedDate", "body", "files"])) return null;
  const { subject, fromName, fromDomain, receivedDate, body, files } = raw;
  if (typeof subject !== "string" || typeof fromName !== "string" || typeof fromDomain !== "string" || typeof receivedDate !== "string" || typeof body !== "string") return null;
  if (subject.length > LIMITS.subject || fromName.length > LIMITS.fromName || fromDomain.length > LIMITS.fromDomain || !/^[^\s@<>]*$/.test(fromDomain)) return null;
  if (body.length > LIMITS.body || !validDate(receivedDate)) return null;
  if (!Array.isArray(files) || files.length > MAX_FILES) return null;
  let total = 0;
  const out: QuoteFile[] = [];
  for (const f of files) {
    if (!isObj(f) || !sameKeys(f, ["name", "mime", "dataBase64"])) return null;
    const { name, mime, dataBase64 } = f;
    if (typeof name !== "string" || name.length > LIMITS.fileName || typeof mime !== "string" || !(MIME_TYPES as readonly string[]).includes(mime) || typeof dataBase64 !== "string") return null;
    total += dataBase64.length;
    const n = decodedBytes(dataBase64);
    if (n === null || n > MAX_FILE_BYTES || total > MAX_FILES_BASE64) return null;
    out.push({ name, mime: mime as QuoteFile["mime"], dataBase64 });
  }
  return { subject, fromName, fromDomain, receivedDate, body, files: out };
}

/** Control characters become a space, markers are removed (the filename and email fields go to the model as data). */
export const oneLine = (s: string, max: number) => stripMarkers(s).replace(/\p{Cc}+/gu, " ").trim().slice(0, max);

/** The one `input` message: delimited email text first (built by the caller), then one input_file per attachment. */
export function buildMessages(text: string, files: QuoteFile[]): unknown[] {
  return [{
    role: "user",
    content: [
      { type: "input_text", text },
      ...files.map((f) => ({ type: "input_file", filename: `${oneLine(f.name.replace(/\.(pdf|xlsx)$/i, ""), FILENAME_BASE_MAX) || "attachment"}.${f.mime === MIME_TYPES[0] ? "pdf" : "xlsx"}`, file_data: `data:${f.mime};base64,${f.dataBase64}` })),
    ],
  }];
}

const cut = (s: string, max: number) => {
  const t = s.slice(0, max);
  return /[\uD800-\uDBFF]$/.test(t) ? t.slice(0, -1) : t; // no lone high surrogate
};
const text = (v: string | null, max: number): string | null => {
  if (v === null) return null;
  const t = cut(v.replace(/\p{Cc}+/gu, " ").replace(/[\p{Cf}\u2028\u2029]/gu, "").trim(), max); // Cc to space; bidi, zero-width and line separators removed
  return t === "" || hasLink(t) ? null : t;
};
const num = (v: number | null, positive = false): number | null => v !== null && Number.isFinite(v) && v >= 0 && v < 1e12 && (!positive || v > 0) ? v : null;

export type Parsed = { ok: true; isSupplierQuote: boolean; confidence: Confidence | null; rows: QuoteRow[]; truncated: boolean; dropped: number } | { ok: false; why: "schema" | "incomplete" };

/** Strict parse of the Responses API result plus the sanitising of spec decision 6. receivedDate and source are set here from the request, never by the model. */
export function parseOutput(res: unknown, req: Pick<ExtractRequest, "subject" | "receivedDate">): Parsed {
  const t = singleOutputText(res);
  if (t === null) return { ok: false, why: (res as { status?: unknown } | null)?.status === "incomplete" ? "incomplete" : "schema" };
  let p: unknown;
  try {
    p = JSON.parse(t);
  } catch {
    return { ok: false, why: "schema" };
  }
  const bad = { ok: false, why: "schema" } as const;
  if (!isObj(p) || !sameKeys(p, ["isSupplierQuote", "confidence", "rows"]) || typeof p.isSupplierQuote !== "boolean" || !Array.isArray(p.rows)) return bad;
  if (p.confidence !== null && !(CONFIDENCE as readonly unknown[]).includes(p.confidence)) return bad;
  const confidence = p.confidence as Confidence | null;
  if (!p.isSupplierQuote) return { ok: true, isSupplierQuote: false, confidence, rows: [], truncated: false, dropped: 0 };
  const subj = oneLine(req.subject, LIMITS.subject);
  // Origem follows the row rules: a subject with a link, address or angle bracket is left out (decision 6, Q-13).
  const source = subj === "" || hasLink(subj) || /[<>]/.test(subj) ? `(${req.receivedDate})` : `${subj} (${req.receivedDate})`;
  const rows: QuoteRow[] = [];
  let dropped = 0;
  for (const r of p.rows.slice(0, MAX_ROWS)) {
    if (!isObj(r) || !sameKeys(r, ROW_KEYS)) return bad;
    for (const k of ROW_KEYS) {
      const v = r[k], isNum = k === "quantity" || k === "unitPrice" || k === "lineTotal";
      if (v !== null && typeof v !== (isNum ? "number" : "string")) return bad;
    }
    const s = (k: string) => r[k] as string | null;
    if (ROW_KEYS.some((k) => typeof r[k] === "string" && /[<>]/.test(r[k] as string))) {
      dropped++; // dropped, not sanitised
      continue;
    }
    const cur = s("currency")?.trim() ?? null;
    rows.push({
      receivedDate: req.receivedDate, source,
      coordinator: text(s("coordinator"), TEXT_CAPS.other), supplier: text(s("supplier"), TEXT_CAPS.other), supplierContact: text(s("supplierContact"), TEXT_CAPS.other),
      reference: text(s("reference"), TEXT_CAPS.other), item: text(s("item"), TEXT_CAPS.item),
      quantity: num(r.quantity as number | null, true), unit: text(s("unit"), TEXT_CAPS.other), unitPrice: num(r.unitPrice as number | null), lineTotal: num(r.lineTotal as number | null),
      currency: cur !== null && /^[A-Z]{3}$/.test(cur) ? cur : null,
      vatIncluded: (VAT as readonly unknown[]).includes(r.vatIncluded) ? r.vatIncluded as Vat : "desconhecido",
      deliveryTime: text(s("deliveryTime"), TEXT_CAPS.other), validity: text(s("validity"), TEXT_CAPS.other), conditions: text(s("conditions"), TEXT_CAPS.conditions),
      confidence: (CONFIDENCE as readonly unknown[]).includes(r.confidence) ? r.confidence as Confidence : "baixa",
    });
  }
  return { ok: true, isSupplierQuote: true, confidence, rows, truncated: p.rows.length > MAX_ROWS, dropped };
}
