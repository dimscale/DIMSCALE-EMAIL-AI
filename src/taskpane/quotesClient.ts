/* global fetch, AbortController, AbortSignal, setTimeout, clearTimeout */
// F-014: call to the extract-quotes function with the backend Entra token (never the Graph token).
import { getTokenSilent } from "./auth";
import { EXTRACT_URL } from "./config";
import type { FileMime } from "./quotesGraph";

export type QuoteConfidence = "alta" | "media" | "baixa";
export type Vat = "sim" | "não" | "desconhecido";

export type ExtractPayload = {
  subject: string;
  fromName: string;
  fromDomain: string; // domain only
  receivedDate: string; // YYYY-MM-DD
  body: string;
  files: { name: string; mime: FileMime; dataBase64: string }[];
};

export type ExtractedRow = {
  receivedDate: string | null;
  source: string | null;
  coordinator: string | null;
  supplier: string | null;
  supplierContact: string | null;
  reference: string | null;
  item: string | null;
  quantity: number | null;
  unit: string | null;
  unitPrice: number | null;
  lineTotal: number | null;
  currency: string | null;
  vatIncluded: Vat;
  deliveryTime: string | null;
  validity: string | null;
  conditions: string | null;
  confidence: QuoteConfidence;
};

export type ExtractErrorCode =
  | "unauthorized"
  | "payload"
  | "cap"
  | "disabled"
  | "not_configured"
  | "not_allowed"
  | "unavailable"
  | "rejected"
  | "invalid"
  | "other";

export type ExtractResult =
  | {
      kind: "ok";
      isSupplierQuote: boolean;
      confidence: QuoteConfidence | null;
      rows: ExtractedRow[];
      truncated: boolean; // the server cut the list at 60 rows
      dropped: number; // rows the server removed (invalid content)
    }
  | { kind: "aborted" }
  | { kind: "error"; code: ExtractErrorCode };

const CONF = ["alta", "media", "baixa"] as const;
const VAT = ["sim", "não", "desconhecido"] as const;
const str = (v: unknown) => (typeof v === "string" ? v : null);
const num = (v: unknown) => (typeof v === "number" && Number.isFinite(v) ? v : null);
const oneOf = <T extends string>(list: readonly T[], v: unknown): T | null =>
  typeof v === "string" && (list as readonly string[]).includes(v) ? (v as T) : null;

// Defensive: a row that is not the frozen shape is dropped, never displayed half-parsed.
function parseRow(r: any): ExtractedRow | null {
  const confidence = oneOf(CONF, r?.confidence);
  const vatIncluded = oneOf(VAT, r?.vatIncluded);
  if (!r || !confidence || !vatIncluded) return null;
  return {
    receivedDate: str(r.receivedDate),
    source: str(r.source),
    coordinator: str(r.coordinator),
    supplier: str(r.supplier),
    supplierContact: str(r.supplierContact),
    reference: str(r.reference),
    item: str(r.item),
    quantity: num(r.quantity),
    unit: str(r.unit),
    unitPrice: num(r.unitPrice),
    lineTotal: num(r.lineTotal),
    currency: str(r.currency),
    vatIncluded,
    deliveryTime: str(r.deliveryTime),
    validity: str(r.validity),
    conditions: str(r.conditions),
    confidence,
  };
}

export async function extractQuotes(
  payload: ExtractPayload,
  signal?: AbortSignal
): Promise<ExtractResult> {
  if (signal?.aborted) return { kind: "aborted" };
  const auth = await getTokenSilent();
  if (signal?.aborted) return { kind: "aborted" };
  if (auth.kind !== "token") return { kind: "error", code: "unauthorized" };
  const ctrl = new AbortController();
  const onAbort = () => ctrl.abort();
  signal?.addEventListener("abort", onAbort);
  const timer = setTimeout(() => ctrl.abort(), 100000); // the function allows up to 90 s for OpenAI
  try {
    const res = await fetch(EXTRACT_URL, {
      method: "POST",
      headers: { Authorization: `Bearer ${auth.token}`, "Content-Type": "application/json" },
      body: JSON.stringify(payload),
      signal: ctrl.signal,
    });
    const body = await res.json().catch(() => null);
    const error = body?.error;
    if (!res.ok) {
      const s = res.status;
      const code: ExtractErrorCode =
        s === 401
          ? "unauthorized"
          : s === 403 && error === "not_allowed"
            ? "not_allowed"
            : s === 413 || s === 422
              ? "payload"
              : s === 429 && error === "cap_reached"
                ? "cap"
                : s === 503 && error === "disabled"
                  ? "disabled"
                  : s === 503 && error === "ai_not_configured"
                    ? "not_configured"
                    : s === 503 && error === "ai_unavailable"
                      ? body?.retryable === true
                        ? "unavailable"
                        : "rejected"
                      : s === 502 && error === "ai_output_invalid"
                        ? "invalid"
                        : "other";
      return { kind: "error", code };
    }
    if (body?.ok !== true || typeof body.isSupplierQuote !== "boolean" || !Array.isArray(body.rows))
      return { kind: "error", code: "other" };
    return {
      kind: "ok",
      isSupplierQuote: body.isSupplierQuote,
      confidence: oneOf(CONF, body.confidence),
      truncated: body.truncated === true,
      dropped: Number.isInteger(body.dropped) && body.dropped > 0 ? body.dropped : 0,
      rows: body.isSupplierQuote
        ? body.rows.map(parseRow).filter((r: ExtractedRow | null): r is ExtractedRow => r !== null)
        : [],
    };
  } catch {
    if (signal?.aborted) return { kind: "aborted" };
    return { kind: "error", code: "unavailable" }; // network error or timeout
  } finally {
    signal?.removeEventListener("abort", onAbort);
    clearTimeout(timer);
  }
}
