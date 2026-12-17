/* global process */
// QA (independent) for F-014 plan step 6: the pane copy of the extract-quotes limits, MIME types and error codes must be
// equal or stricter than the server contract. The Deno sources are read as text (no shared module). Mocks: auth and fetch only.
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("./auth", () => ({ getTokenSilent: vi.fn() }));
import { getTokenSilent } from "./auth";
import { QUOTES_LIMITS as L } from "./config";
import { extractQuotes } from "./quotesClient";
import { PDF_MIME, XLSX_MIME } from "./quotesGraph";

const read = (p: string) => readFileSync(resolve(process.cwd(), p), "utf8");
const contract = read("supabase/functions/extract-quotes/contract.ts");
const handler = read("supabase/functions/extract-quotes/handler.ts");
const client = read("src/taskpane/quotesClient.ts");

/** `export const NAME = a * b;` with digits, underscores and `*` only. Anything else fails the test loudly. */
const constant = (name: string): number => {
  const m = new RegExp(`export const ${name} = ([^;]+);`).exec(contract);
  if (!m || !/^[\d_\s*]+$/.test(m[1])) throw new Error(`cannot read ${name}`);
  return m[1].split("*").reduce((acc, part) => acc * Number(part.replace(/_/g, "").trim()), 1);
};
const limits = Object.fromEntries(
  [
    ...(/export const LIMITS = \{([^}]*)\}/.exec(contract)?.[1] ?? "").matchAll(/(\w+):\s*(\d+)/g),
  ].map((m) => [m[1], Number(m[2])])
) as Record<string, number>;
const mimes = [
  ...(/export const MIME_TYPES = \[([^\]]*)\]/.exec(contract)?.[1] ?? "").matchAll(/"([^"]+)"/g),
].map((m) => m[1]);
const errorCodes = Object.fromEntries(
  [
    ...(/export const ERROR_CODES = \{([\s\S]*?)\} as const;/.exec(contract)?.[1] ?? "").matchAll(
      /^\s*(\w+):\s*(\d+),/gm
    ),
  ].map((m) => [m[1], Number(m[2])])
) as Record<string, number>;

describe("F-014 parity: pane limits are equal or stricter than the server contract", () => {
  it("the server contract carries the spec values (decisions 4 and 6, Q-7)", () => {
    expect(constant("MAX_FILE_BYTES")).toBe(4 * 1024 * 1024);
    expect(constant("MAX_FILES")).toBe(3);
    expect(constant("MAX_FILES_BASE64")).toBe(8 * 1024 * 1024);
    expect(constant("MAX_ROWS")).toBe(60);
    expect(limits).toMatchObject({ subject: 200, fromName: 100, fromDomain: 253, body: 12000 });
  });

  it("every pane cap is at most the server cap", () => {
    expect(L.fileBytes).toBeLessThanOrEqual(constant("MAX_FILE_BYTES"));
    expect(L.filesPerEmail).toBeLessThanOrEqual(constant("MAX_FILES"));
    expect(L.requestBase64).toBeLessThanOrEqual(constant("MAX_FILES_BASE64"));
    expect(L.bodyChars).toBeLessThanOrEqual(limits.body);
    expect(L.subjectChars).toBeLessThanOrEqual(limits.subject);
    expect(L.fromNameChars).toBeLessThanOrEqual(limits.fromName);
    expect(L.fromDomainChars).toBeLessThanOrEqual(limits.fromDomain);
    expect(L.fileNameChars).toBeLessThanOrEqual(limits.fileName);
  });

  it("the text limits are equal (the spec fixes them), not just stricter", () => {
    expect({
      body: L.bodyChars,
      subject: L.subjectChars,
      fromName: L.fromNameChars,
      fromDomain: L.fromDomainChars,
    }).toEqual({
      body: limits.body,
      subject: limits.subject,
      fromName: limits.fromName,
      fromDomain: limits.fromDomain,
    });
  });

  it("the largest request the pane can build fits the server raw cap (worst case: every body char escaped)", () => {
    const worstBodyJson = L.bodyChars * 6; // a \uXXXX escape per character
    expect(constant("MAX_RAW")).toBeGreaterThanOrEqual(L.requestBase64 + worstBodyJson + 4096);
  });

  it("the MIME list is the same as the pane's (PDF and XLSX, nothing else)", () => {
    expect(mimes).toEqual([PDF_MIME, XLSX_MIME]);
  });

  it("the error codes the pane maps exist in the contract, with the status the pane expects", () => {
    // Matched by the error string in the pane (error === "...") and by the status in the handler.
    const byError: [string, number][] = [
      ["not_allowed", 403],
      ["cap_reached", 429],
      ["disabled", 503],
      ["ai_not_configured", 503],
      ["ai_unavailable", 503],
      ["ai_output_invalid", 502],
    ];
    for (const [code, status] of byError) {
      expect(errorCodes[code], code).toBe(status);
      expect(client, code).toContain(`error === "${code}"`);
      expect(handler, code).toMatch(new RegExp(`error: "${code}"[^\\n]*\\b${status}\\)`));
    }
    // Matched by the HTTP status alone in the pane.
    const byStatus: [string, number, string][] = [
      ["unauthorized", 401, "s === 401"],
      ["payload_too_large", 413, "s === 413 || s === 422"],
      ["payload_invalid", 422, "s === 413 || s === 422"],
    ];
    for (const [code, status, paneCheck] of byStatus) {
      expect(errorCodes[code], code).toBe(status);
      expect(client, code).toContain(paneCheck);
      expect(handler, code).toMatch(new RegExp(`error: "${code}"[^\\n]*\\b${status}\\)`));
    }
  });

  it("the 200 response carries truncated and dropped in the contract, the handler and the pane", () => {
    expect(contract).toMatch(/truncated: boolean; dropped: number/);
    expect(handler).toContain("truncated: out.truncated, dropped: out.dropped");
    expect(client).toContain("truncated: body.truncated === true");
    expect(client).toMatch(
      /dropped: Number\.isInteger\(body\.dropped\) && body\.dropped > 0 \? body\.dropped : 0/
    );
  });
});

describe("F-014 parity: the pane reads truncated and dropped from a 200 response", () => {
  const row = {
    receivedDate: "2026-12-10",
    source: "s (2026-12-10)",
    coordinator: null,
    supplier: "F",
    supplierContact: null,
    reference: null,
    item: "i",
    quantity: 1,
    unit: null,
    unitPrice: 2,
    lineTotal: 2,
    currency: "EUR",
    vatIncluded: "sim",
    deliveryTime: null,
    validity: null,
    conditions: null,
    confidence: "alta",
  };
  const payload = {
    subject: "s",
    fromName: "n",
    fromDomain: "d.pt",
    receivedDate: "2026-12-10",
    body: "b",
    files: [],
  };
  let f: ReturnType<typeof vi.fn>;
  beforeEach(() => {
    f = vi.fn();
    vi.stubGlobal("fetch", f);
    (getTokenSilent as any).mockResolvedValue({ kind: "token", token: "BACKEND" });
  });
  afterEach(() => vi.unstubAllGlobals());
  const ok = (extra: Record<string, unknown>) => ({
    ok: true,
    status: 200,
    json: async () => ({
      ok: true,
      isSupplierQuote: true,
      confidence: "alta",
      rows: [row],
      ...extra,
    }),
  });

  it("truncated and dropped are passed on as given", async () => {
    f.mockResolvedValueOnce(ok({ truncated: true, dropped: 3 }));
    expect(await extractQuotes(payload)).toMatchObject({ kind: "ok", truncated: true, dropped: 3 });
  });

  it("missing, non-boolean, negative or fractional values become false and 0", async () => {
    f.mockResolvedValueOnce(ok({}));
    expect(await extractQuotes(payload)).toMatchObject({ truncated: false, dropped: 0 });
    f.mockResolvedValueOnce(ok({ truncated: "yes", dropped: -1 }));
    expect(await extractQuotes(payload)).toMatchObject({ truncated: false, dropped: 0 });
    f.mockResolvedValueOnce(ok({ truncated: true, dropped: 1.5 }));
    expect(await extractQuotes(payload)).toMatchObject({ truncated: true, dropped: 0 });
  });

  it("a not-a-quote answer has no rows whatever truncated and dropped say", async () => {
    f.mockResolvedValueOnce({
      ok: true,
      status: 200,
      json: async () => ({
        ok: true,
        isSupplierQuote: false,
        confidence: null,
        rows: [row],
        truncated: false,
        dropped: 0,
      }),
    });
    expect(await extractQuotes(payload)).toMatchObject({
      kind: "ok",
      isSupplierQuote: false,
      rows: [],
    });
  });
});
