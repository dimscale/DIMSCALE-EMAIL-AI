/* global AbortController, AbortSignal, setTimeout */
import { beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("./quotesGraph", async (orig) => ({
  ...(await orig<typeof import("./quotesGraph")>()),
  readEmail: vi.fn(),
}));
vi.mock("./quotesClient", () => ({ extractQuotes: vi.fn() }));
import { extractQuotes } from "./quotesClient";
import { readEmail } from "./quotesGraph";
import { runExtraction } from "./quotesRun";

const cand = (i: number, o: Record<string, unknown> = {}) => ({
  id: "g" + i,
  internetMessageId: `<m${i}@x>`,
  receivedDate: "2026-12-10",
  subject: "S" + i,
  fromName: "N",
  fromDomain: "f.pt",
  hasAttachments: true,
  ...o,
});
const row = {
  receivedDate: "2026-12-10",
  source: "s",
  coordinator: null,
  supplier: "F",
  supplierContact: null,
  reference: null,
  item: "i",
  quantity: 1,
  unit: null,
  unitPrice: 1,
  lineTotal: 1,
  currency: null,
  vatIncluded: "sim",
  deliveryTime: null,
  validity: null,
  conditions: null,
  confidence: "alta",
};
const okRead = { kind: "ok", body: "texto", files: [], skipped: [] };
const hooks = () => ({ onStart: vi.fn(), onEmail: vi.fn() });
beforeEach(() => {
  (readEmail as any).mockReset().mockResolvedValue(okRead);
  (extractQuotes as any)
    .mockReset()
    .mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row] });
});

describe("runExtraction (F-014/AC-9, AC-20, AC-21)", () => {
  it("keeps at most 2 emails in flight and adds the internetMessageId to the rows", async () => {
    let now = 0;
    let max = 0;
    (readEmail as any).mockImplementation(async () => {
      now++;
      max = Math.max(max, now);
      await new Promise((r) => setTimeout(r, 5));
      now--;
      return okRead;
    });
    const h = hooks();
    const r = await runExtraction(
      "G",
      [1, 2, 3, 4, 5].map((i) => cand(i)),
      new Set(),
      h,
      new AbortController().signal
    );
    expect(max).toBe(2);
    expect(r).toEqual({ stopped: null, cancelled: false });
    expect(h.onEmail).toHaveBeenCalledTimes(5);
    expect(h.onEmail.mock.calls[0][2][0].internetMessageId).toMatch(/^<m\d@x>$/);
  });

  it("processes each internetMessageId once, also across runs of the session", async () => {
    const seen = new Set<string>();
    const h = hooks();
    await runExtraction(
      "G",
      [cand(1), cand(1, { id: "other" })],
      seen,
      h,
      new AbortController().signal
    );
    expect(extractQuotes).toHaveBeenCalledTimes(1);
    expect(h.onEmail.mock.calls.map((c) => c[1].kind).sort()).toEqual(["quote", "repeat"]);
    const h2 = hooks();
    await runExtraction("G", [cand(1)], seen, h2, new AbortController().signal);
    expect(h2.onEmail.mock.calls[0][1].kind).toBe("repeat");
    expect(extractQuotes).toHaveBeenCalledTimes(1);
  });

  it("does not dedup a null internetMessageId", async () => {
    await runExtraction(
      "G",
      [cand(1, { internetMessageId: null }), cand(2, { internetMessageId: null })],
      new Set(),
      hooks(),
      new AbortController().signal
    );
    expect(extractQuotes).toHaveBeenCalledTimes(2);
  });

  it("reports not-a-quote, read failures and extract failures and keeps going", async () => {
    (readEmail as any).mockResolvedValueOnce({ kind: "failed", reason: "server" });
    (extractQuotes as any)
      .mockResolvedValueOnce({ kind: "ok", isSupplierQuote: false, confidence: null, rows: [] })
      .mockResolvedValueOnce({ kind: "error", code: "unavailable" })
      .mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row] });
    const h = hooks();
    const r = await runExtraction(
      "G",
      [1, 2, 3, 4].map((i) => cand(i)),
      new Set(),
      h,
      new AbortController().signal
    );
    expect(r.stopped).toBeNull();
    expect(h.onEmail.mock.calls.map((c) => c[1].kind).sort()).toEqual([
      "extractFailed",
      "notQuote",
      "quote",
      "readFailed",
    ]);
  });

  it("skips emails with no text and no files without calling the backend", async () => {
    (readEmail as any).mockResolvedValue({
      kind: "ok",
      body: "",
      files: [],
      skipped: [{ name: "a", reason: "type" }],
    });
    const h = hooks();
    await runExtraction("G", [cand(1)], new Set(), h, new AbortController().signal);
    expect(extractQuotes).not.toHaveBeenCalled();
    expect(h.onEmail.mock.calls[0][1].kind).toBe("noContent");
  });

  it.each(["unauthorized", "cap", "disabled", "not_configured", "not_allowed"])(
    "stops the run on %s",
    async (code) => {
      (extractQuotes as any)
        .mockResolvedValueOnce({ kind: "error", code })
        .mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: null, rows: [row] });
      const h = hooks();
      const r = await runExtraction(
        "G",
        [1, 2, 3, 4, 5, 6].map((i) => cand(i)),
        new Set(),
        h,
        new AbortController().signal
      );
      expect(r.stopped).toBe(code);
      expect(extractQuotes).toHaveBeenCalledTimes(2); // the second email was already in flight, nothing new starts
    }
  );

  it("stops with noAccess when no token can be had", async () => {
    const r = await runExtraction(
      async () => null,
      [cand(1), cand(2)],
      new Set(),
      hooks(),
      new AbortController().signal
    );
    expect(r.stopped).toBe("noAccess");
  });

  it("aborts in-flight work on cancel and ignores late responses", async () => {
    const c = new AbortController();
    const resolvers: ((v: unknown) => void)[] = [];
    (extractQuotes as any).mockImplementation(() => new Promise((r) => resolvers.push(r)));
    const h = hooks();
    const p = runExtraction("G", [cand(1), cand(2), cand(3)], new Set(), h, c.signal);
    await new Promise((r) => setTimeout(r, 10));
    const signals = (readEmail as any).mock.calls.map((x: any[]) => x[3] as AbortSignal);
    c.abort();
    expect(signals.every((s: AbortSignal) => s.aborted)).toBe(true);
    for (const r of resolvers)
      r({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row] });
    const r = await p;
    expect(h.onEmail).not.toHaveBeenCalled();
    expect(r.cancelled).toBe(true);
    expect((readEmail as any).mock.calls.length).toBeLessThanOrEqual(2);
  });
});
