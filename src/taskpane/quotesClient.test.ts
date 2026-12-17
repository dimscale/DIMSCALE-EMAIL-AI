/* global AbortController */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("./auth", () => ({ getTokenSilent: vi.fn() }));
import { getTokenSilent } from "./auth";
import { extractQuotes } from "./quotesClient";
import { buildPayload } from "./quotesRun";

const payload = {
  subject: "s",
  fromName: "n",
  fromDomain: "d.pt",
  receivedDate: "2026-12-10",
  body: "b",
  files: [],
};
const okRow = {
  receivedDate: "2026-12-10",
  source: "s <x>",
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
const res = (body: unknown, status = 200) => ({ ok: status < 400, status, json: async () => body });
let f: ReturnType<typeof vi.fn>;
beforeEach(() => {
  f = vi.fn();
  vi.stubGlobal("fetch", f);
  (getTokenSilent as any).mockResolvedValue({ kind: "token", token: "BACKEND" });
});
afterEach(() => vi.unstubAllGlobals());

describe("extractQuotes (F-014/AC-19)", () => {
  it("POSTs the payload to extract-quotes with the backend token only", async () => {
    f.mockResolvedValue(
      res({ ok: true, isSupplierQuote: true, confidence: "alta", rows: [okRow] })
    );
    const r = await extractQuotes(payload);
    const [url, init] = f.mock.calls[0];
    expect(url).toBe("https://qepzpkseyzclxnqguqta.supabase.co/functions/v1/extract-quotes");
    expect(init.method).toBe("POST");
    expect(init.headers.Authorization).toBe("Bearer BACKEND");
    expect(JSON.parse(init.body)).toEqual(payload);
    expect(r).toMatchObject({ kind: "ok", isSupplierQuote: true, truncated: false, dropped: 0 });
    f.mockResolvedValueOnce(
      res({
        ok: true,
        isSupplierQuote: true,
        confidence: "alta",
        rows: [okRow],
        truncated: true,
        dropped: 3,
      })
    );
    expect(await extractQuotes(payload)).toMatchObject({ truncated: true, dropped: 3 });
  });

  it("drops malformed rows and returns no rows when it is not a quote", async () => {
    f.mockResolvedValueOnce(
      res({
        ok: true,
        isSupplierQuote: true,
        confidence: null,
        rows: [okRow, { ...okRow, confidence: "x" }, null, { ...okRow, quantity: "9" }],
      })
    );
    const r: any = await extractQuotes(payload);
    expect(r.rows).toHaveLength(2);
    expect(r.rows[1].quantity).toBeNull();
    f.mockResolvedValueOnce(
      res({ ok: true, isSupplierQuote: false, confidence: null, rows: [okRow] })
    );
    expect(((await extractQuotes(payload)) as any).rows).toEqual([]);
  });

  it("maps the backend error codes like analyzeClient", async () => {
    const cases: [number, unknown, string][] = [
      [401, { error: "unauthorized" }, "unauthorized"],
      [403, { error: "not_allowed" }, "not_allowed"],
      [413, { error: "payload_too_large" }, "payload"],
      [422, { error: "payload_invalid" }, "payload"],
      [429, { error: "cap_reached" }, "cap"],
      [503, { error: "disabled" }, "disabled"],
      [503, { error: "ai_not_configured" }, "not_configured"],
      [503, { error: "ai_unavailable", retryable: true, why: "timeout" }, "unavailable"],
      [503, { error: "ai_unavailable", retryable: false }, "rejected"],
      [502, { error: "ai_output_invalid", why: "schema" }, "invalid"],
      [500, { error: "server_error" }, "other"],
    ];
    for (const [status, body, code] of cases) {
      f.mockResolvedValueOnce(res({ ok: false, ...(body as object) }, status));
      expect(await extractQuotes(payload)).toEqual({ kind: "error", code });
    }
  });

  it("errors on a failed token, a network error and a non-JSON body; aborts on the signal", async () => {
    (getTokenSilent as any).mockResolvedValueOnce({ kind: "interaction" });
    expect(await extractQuotes(payload)).toEqual({ kind: "error", code: "unauthorized" });
    f.mockRejectedValueOnce(new Error("net"));
    expect(await extractQuotes(payload)).toEqual({ kind: "error", code: "unavailable" });
    f.mockResolvedValueOnce({
      ok: true,
      status: 200,
      json: async () => Promise.reject(new Error("x")),
    });
    expect(await extractQuotes(payload)).toEqual({ kind: "error", code: "other" });
    const c = new AbortController();
    c.abort();
    expect(await extractQuotes(payload, c.signal)).toEqual({ kind: "aborted" });
  });
});

describe("buildPayload (F-014/AC-19)", () => {
  it("has exactly the contract keys and cuts hostile fields", () => {
    const p = buildPayload(
      {
        id: "GRAPHID",
        internetMessageId: "<m@x>",
        receivedDate: "2026-12-10",
        subject: "s".repeat(300),
        fromName: "n".repeat(300),
        fromDomain: "forn.pt",
        hasAttachments: true,
      },
      {
        kind: "ok",
        body: "b".repeat(20000),
        files: [{ name: "n".repeat(200), mime: "application/pdf", dataBase64: "QQ==" }],
        skipped: [],
      }
    );
    expect(Object.keys(p).sort()).toEqual([
      "body",
      "files",
      "fromDomain",
      "fromName",
      "receivedDate",
      "subject",
    ]);
    expect(Object.keys(p.files[0]).sort()).toEqual(["dataBase64", "mime", "name"]);
    expect(p.subject).toHaveLength(200);
    expect(p.fromName).toHaveLength(100);
    expect(p.body).toHaveLength(12000);
    expect(p.files[0].name).toHaveLength(120);
    expect(JSON.stringify(p)).not.toMatch(/GRAPHID|<m@x>|@/);
  });
});
