/* global AbortController, AbortSignal, URL, setTimeout */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { clampRange, listCandidates, mapLimit, readEmail } from "./quotesGraph";

const res = (body: unknown, status = 200) => ({ ok: status < 400, status, json: async () => body });
const msg = (o: Record<string, unknown> = {}) => ({
  id: "AAA=",
  internetMessageId: "<a@x>",
  receivedDateTime: "2026-12-10T09:00:00Z",
  subject: "Cotação obra 12",
  from: { emailAddress: { name: "Rui", address: "rui@fornecedor.pt" } },
  hasAttachments: true,
  isDraft: false,
  ...o,
});
const range = { from: new Date("2026-12-01T00:00:00Z"), to: new Date("2026-12-10T00:00:00Z") };
let f: ReturnType<typeof vi.fn>;
beforeEach(() => {
  f = vi.fn();
  vi.stubGlobal("fetch", f);
});
afterEach(() => vi.unstubAllGlobals());

describe("listCandidates (F-014/AC-2, AC-3)", () => {
  it("sends one GET with the exact query, built from Date objects", async () => {
    f.mockResolvedValue(res({ value: [msg()] }));
    const r = await listCandidates("TOK", range, false);
    expect(f).toHaveBeenCalledTimes(1);
    const [url, init] = f.mock.calls[0];
    const u = new URL(url);
    expect(u.origin + u.pathname).toBe(
      "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages"
    );
    expect(u.searchParams.get("$select")).toBe(
      "id,internetMessageId,receivedDateTime,subject,from,hasAttachments,isDraft,conversationId"
    );
    expect(u.searchParams.get("$select")).not.toMatch(/body/i);
    expect(u.searchParams.get("$filter")).toBe(
      "receivedDateTime ge 2026-12-01T00:00:00.000Z and receivedDateTime le 2026-12-10T00:00:00.000Z"
    );
    expect(u.searchParams.get("$orderby")).toBe("receivedDateTime desc");
    expect(u.searchParams.get("$top")).toBe("50");
    expect(init.method).toBe("GET");
    expect(init.signal).toBeInstanceOf(AbortSignal);
    expect(r.kind === "ok" && r.candidates).toHaveLength(1);
  });

  it("rejects an invalid date without any request", async () => {
    const r = await listCandidates("T", { from: new Date("x"), to: new Date() }, false);
    expect(r.kind).toBe("failed");
    expect(f).not.toHaveBeenCalled();
  });

  it("clamps the range to 31 days", async () => {
    const c = clampRange(new Date("2026-01-01T00:00:00Z"), new Date("2026-12-10T00:00:00Z"));
    expect(c.clamped).toBe(true);
    expect(c.to.getTime() - c.from.getTime()).toBe(31 * 86400000);
    f.mockResolvedValue(res({ value: [] }));
    const r = await listCandidates(
      "T",
      { from: new Date("2026-01-01"), to: new Date("2026-12-10") },
      false
    );
    expect(r.kind === "ok" && r.clamped).toBe(true);
  });

  it("applies the candidate rules; includeAll widens only the attachment/keyword rule", async () => {
    const value = [
      msg({ id: "1" }),
      msg({ id: "draft", isDraft: true }),
      msg({ id: "tenant", from: { emailAddress: { name: "x", address: "ana@dimscale.com" } } }),
      msg({ id: "sub", from: { emailAddress: { name: "x", address: "ana@eu.dimscale.com" } } }),
      msg({ id: "nr", from: { emailAddress: { name: "x", address: "noreply@forn.pt" } } }),
      msg({ id: "none", hasAttachments: false, subject: "Olá" }),
      msg({ id: "kw", hasAttachments: false, subject: "ORCAMENTO urgente" }),
      msg({ id: "kw2", hasAttachments: false, subject: "Pedido de preço" }),
    ];
    f.mockResolvedValue(res({ value }));
    const a = await listCandidates("T", range, false);
    expect(a.kind === "ok" && a.candidates.map((c) => c.id)).toEqual(["1", "kw", "kw2"]);
    const b = await listCandidates("T", range, true);
    expect(b.kind === "ok" && b.candidates.map((c) => c.id)).toEqual(["1", "none", "kw", "kw2"]);
  });

  it("keeps the domain only, drops an address-like name, cleans the subject", async () => {
    f.mockResolvedValue(
      res({
        value: [
          msg({
            subject: "<b>x</b>\nEve\u0007",
            from: { emailAddress: { name: "eve@evil.test", address: "Eve@Evil.Test" } },
          }),
        ],
      })
    );
    const r = await listCandidates("T", range, false);
    const c = r.kind === "ok" ? r.candidates[0] : null;
    expect(c?.fromName).toBe("");
    expect(c?.fromDomain).toBe("evil.test");
    expect(c?.subject).toBe("<b>x</b> Eve");
    expect(JSON.stringify(c)).not.toContain("Eve@");
  });

  it("follows nextLink only below 50 candidates, max 5 pages, only https graph.microsoft.com", async () => {
    f.mockResolvedValueOnce(
      res({ value: [msg({ id: "a" })], "@odata.nextLink": "https://evil.test/x" })
    );
    await listCandidates("T", range, false);
    expect(f).toHaveBeenCalledTimes(1);

    f.mockReset();
    f.mockResolvedValueOnce(
      res({ value: [msg({ id: "a" })], "@odata.nextLink": "http://graph.microsoft.com/x" })
    );
    await listCandidates("T", range, false);
    expect(f).toHaveBeenCalledTimes(1);

    f.mockReset();
    f.mockImplementation(async () =>
      res({
        value: [msg({ id: "z" + f.mock.calls.length })],
        "@odata.nextLink": "https://graph.microsoft.com/v1.0/next",
      })
    );
    await listCandidates("T", range, false);
    expect(f).toHaveBeenCalledTimes(5);

    f.mockReset();
    const many = Array.from({ length: 60 }, (_, i) => msg({ id: "m" + i }));
    f.mockResolvedValue(
      res({ value: many, "@odata.nextLink": "https://graph.microsoft.com/v1.0/next" })
    );
    const r = await listCandidates("T", range, false);
    expect(f).toHaveBeenCalledTimes(1);
    expect(r.kind === "ok" && r.candidates).toHaveLength(50);
  });

  it("maps failures to closed results (AC-5)", async () => {
    for (const [status, want] of [
      [401, "noAccess"],
      [403, "noAccess"],
      [429, "throttled"],
      [503, "server"],
      [400, "other"],
    ] as const) {
      f.mockResolvedValueOnce(res({ error: { message: "SECRET" } }, status));
      const r: any = await listCandidates("T", range, false);
      expect(r.kind === "noAccess" ? "noAccess" : r.reason).toBe(want);
      expect(JSON.stringify(r)).not.toContain("SECRET");
    }
    f.mockRejectedValueOnce(new TypeError("net"));
    expect((await listCandidates("T", range, false)) as any).toMatchObject({ reason: "network" });
    f.mockResolvedValueOnce({
      ok: true,
      status: 200,
      json: async () => Promise.reject(new Error("x")),
    });
    expect((await listCandidates("T", range, false)) as any).toMatchObject({ reason: "badbody" });
  });

  it("times out after 10 s", async () => {
    vi.useFakeTimers();
    f.mockImplementation(
      (_u: string, init: any) =>
        new Promise((_, rej) => init.signal.addEventListener("abort", () => rej(new Error("a"))))
    );
    const p = listCandidates("T", range, false);
    await vi.advanceTimersByTimeAsync(10001);
    expect(await p).toMatchObject({ kind: "failed", reason: "timeout" });
    vi.useRealTimers();
  });

  it("returns aborted for the caller's signal", async () => {
    const c = new AbortController();
    f.mockImplementation(
      (_u: string, init: any) =>
        new Promise((_, rej) => init.signal.addEventListener("abort", () => rej(new Error("a"))))
    );
    const p = listCandidates("T", range, false, c.signal);
    c.abort();
    expect(await p).toEqual({ kind: "aborted" });
  });
});

const att = (o: Record<string, unknown> = {}) => ({
  "@odata.type": "#microsoft.graph.fileAttachment",
  id: "att1",
  name: "orcamento.pdf",
  contentType: "application/pdf",
  size: 1000,
  isInline: false,
  ...o,
});
const route = (parts: { body?: unknown; list?: unknown; files?: Record<string, unknown> }) =>
  f.mockImplementation(async (url: string) => {
    if (url.includes("/attachments/")) {
      const id = decodeURIComponent(url.split("/attachments/")[1]);
      return res(parts.files?.[id] ?? { contentBytes: "QUJD" });
    }
    if (url.includes("/attachments")) return res(parts.list ?? { value: [] });
    return res(parts.body ?? { uniqueBody: { contentType: "text", content: "Olá" } });
  });

describe("readEmail (F-014/AC-6 to AC-8)", () => {
  it("reads uniqueBody as text with the Prefer header and cuts at 12,000 without a lone surrogate", async () => {
    const content = "a".repeat(11999) + "😀tail";
    route({ body: { uniqueBody: { contentType: "text", content } } });
    const r = await readEmail("T", "id/1+", { usedBase64: 0 });
    expect(r.kind === "ok" && r.body.length).toBe(11999);
    const call = f.mock.calls.find((c) => !c[0].includes("/attachments"))!;
    expect(call[0]).toContain("/me/messages/id%2F1%2B?$select=uniqueBody,subject");
    expect(call[1].headers.Prefer).toBe('outlook.body-content-type="text"');
    expect(call[1].method).toBe("GET");
  });

  it("gives an empty body for HTML or a missing uniqueBody", async () => {
    for (const body of [
      { uniqueBody: { contentType: "html", content: "<p>x</p>" } },
      { uniqueBody: null },
      {},
    ]) {
      route({ body });
      const r = await readEmail("T", "m", { usedBase64: 0 });
      expect(r.kind === "ok" && r.body).toBe("");
    }
  });

  it("keeps only non-inline file PDF/XLSX and names a reason for the rest", async () => {
    route({
      list: {
        value: [
          att({ id: "p", name: "a.pdf" }),
          att({ id: "x", name: "b.xlsx", contentType: "application/octet-stream" }),
          att({ id: "i", name: "logo.png", contentType: "image/png", isInline: true }),
          att({ id: "img", name: "foto.png", contentType: "image/png" }),
          att({
            id: "d",
            name: "c.docx",
            contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          }),
          att({ id: "m", name: "mail.pdf", "@odata.type": "#microsoft.graph.itemAttachment" }),
          att({ id: "r", name: "link.pdf", "@odata.type": "#microsoft.graph.referenceAttachment" }),
        ],
      },
    });
    const r = await readEmail("T", "m", { usedBase64: 0 });
    if (r.kind !== "ok") throw new Error("x");
    expect(r.files.map((x) => x.name).sort()).toEqual(["a.pdf", "b.xlsx"]);
    expect(r.files.find((x) => x.name === "b.xlsx")?.mime).toBe(
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    expect(r.skipped.map((s) => [s.name, s.reason])).toEqual([
      ["foto.png", "type"],
      ["c.docx", "type"],
      ["mail.pdf", "type"],
      ["link.pdf", "type"],
    ]);
  });

  it("retries the list without $select when it is rejected, and ignores contentBytes of the list", async () => {
    f.mockImplementation(async (url: string) => {
      if (url.includes("/attachments?$select")) return res({}, 400);
      if (url.includes("/attachments/")) return res({ contentBytes: "REAL" });
      if (url.endsWith("/attachments")) return res({ value: [att({ contentBytes: "FROMLIST" })] });
      return res({ uniqueBody: { contentType: "text", content: "x" } });
    });
    const r = await readEmail("T", "m", { usedBase64: 0 });
    expect(r.kind === "ok" && r.files[0].dataBase64).toBe("REAL");
  });

  it("caps: size judged before download, 3 files, smallest first, request and run budgets", async () => {
    const MB = 1024 * 1024;
    route({
      list: {
        value: [
          att({ id: "big", name: "big.pdf", size: 5 * MB }),
          att({ id: "a", name: "a.pdf", size: 3 * MB }),
          att({ id: "b", name: "b.pdf", size: 10 }),
          att({ id: "c", name: "c.pdf", size: 20 }),
          att({ id: "d", name: "d.pdf", size: 30 }),
        ],
      },
    });
    const r = await readEmail("T", "m", { usedBase64: 0 });
    if (r.kind !== "ok") throw new Error("x");
    expect(r.files.map((x) => x.name)).toEqual(["b.pdf", "c.pdf", "d.pdf"]);
    expect(r.skipped).toEqual([
      { name: "big.pdf", reason: "tooLarge" },
      { name: "a.pdf", reason: "limit" },
    ]);
    const fetched = f.mock.calls
      .map((c) => c[0] as string)
      .filter((u) => u.includes("/attachments/"));
    expect(fetched.some((u) => u.includes("big") || u.endsWith("/a"))).toBe(false);
    expect(fetched).toHaveLength(3);

    // 8 MB per request: two 4 MB files (5.6 MB base64 each) do not both fit
    route({
      list: {
        value: [
          att({ id: "p", name: "p.pdf", size: 4 * MB }),
          att({ id: "q", name: "q.pdf", size: 4 * MB }),
        ],
      },
    });
    const r2 = await readEmail("T", "m", { usedBase64: 0 });
    expect(r2.kind === "ok" && r2.files).toHaveLength(1);
    expect(r2.kind === "ok" && r2.skipped[0].reason).toBe("limit");

    // 40 MB per run
    route({ list: { value: [att({ size: 1 * MB })] } });
    const r3 = await readEmail("T", "m", { usedBase64: 40 * MB });
    expect(r3.kind === "ok" && r3.skipped[0].reason).toBe("limit");
  });

  it("sanitises attachment names (control characters) and never fails the email for a bad file", async () => {
    route({
      list: {
        value: [att({ id: "ok", name: "a\u0000\nb.pdf" }), att({ id: "bad", name: "bad.pdf" })],
      },
      files: { bad: { error: 1 } },
    });
    const r = await readEmail("T", "m", { usedBase64: 0 });
    if (r.kind !== "ok") throw new Error("x");
    expect(r.files[0].name).toBe("a  b.pdf");
    expect(r.skipped).toEqual([{ name: "bad.pdf", reason: "read" }]);
  });

  it("reports noAccess and failed", async () => {
    f.mockResolvedValue(res({}, 403));
    expect((await readEmail("T", "m", { usedBase64: 0 })).kind).toBe("failed"); // a per-message 403 is that email's failure
    f.mockResolvedValue(res({}, 503));
    expect((await readEmail("T", "m", { usedBase64: 0 })).kind).toBe("failed");
  });
});

describe("mapLimit (F-014/AC-9)", () => {
  it("never runs more than the limit at once and stops starting after abort", async () => {
    let now = 0;
    let max = 0;
    const c = new AbortController();
    const started: number[] = [];
    await mapLimit(
      [1, 2, 3, 4, 5, 6],
      2,
      async (n) => {
        started.push(n);
        now++;
        max = Math.max(max, now);
        await new Promise((r) => setTimeout(r, 5));
        now--;
        if (n === 3) c.abort();
      },
      c.signal
    );
    expect(max).toBe(2);
    expect(started.length).toBeLessThan(6);
  });
});
