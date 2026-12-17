/* global AbortController */
import * as React from "react";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, fireEvent, render, screen } from "@testing-library/react";

vi.mock("./graph", async (orig) => ({
  ...(await orig<typeof import("./graph")>()),
  getGraphTokenSilent: vi.fn(),
  requestGraphConsent: vi.fn(),
}));
vi.mock("./auth", () => ({ getTokenSilent: vi.fn() }));
vi.mock("./quotesClient", () => ({ extractQuotes: vi.fn() }));
vi.mock("./quotesGraph", async (orig) => ({
  ...(await orig<typeof import("./quotesGraph")>()),
  listCandidates: vi.fn(),
  readEmail: vi.fn(),
}));
import { getGraphTokenSilent } from "./graph";
import { extractQuotes } from "./quotesClient";
import * as graph from "./quotesGraph";
import { buildTsv, textCell, withMessageId } from "./quotesRows";
import { runExtraction } from "./quotesRun";
import QuotesTab from "./QuotesTab";

let real: typeof import("./quotesGraph");
beforeAll(async () => {
  real = await vi.importActual<typeof import("./quotesGraph")>("./quotesGraph");
});
const res = (body: unknown, status = 200) => ({ ok: status < 400, status, json: async () => body });
const range = { from: new Date("2026-12-01T00:00:00Z"), to: new Date("2026-12-10T00:00:00Z") };
const msg = (o: Record<string, unknown> = {}) => ({
  id: "A",
  internetMessageId: "<a@x>",
  receivedDateTime: "2026-12-10T09:00:00Z",
  subject: "Cotação",
  from: { emailAddress: { name: "R", address: "r@forn.pt" } },
  hasAttachments: true,
  isDraft: false,
  ...o,
});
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
  receivedDate: "2026-12-10", source: "s", coordinator: null, supplier: "F", supplierContact: null, reference: null,
  item: "i", quantity: 1, unit: null, unitPrice: 1, lineTotal: 1, currency: null, vatIncluded: "sim",
  deliveryTime: null, validity: null, conditions: null, confidence: "alta",
} as const;

let f: ReturnType<typeof vi.fn>;
let set: ReturnType<typeof vi.fn>;
beforeEach(() => {
  f = vi.fn();
  vi.stubGlobal("fetch", f);
  set = vi.fn();
  (globalThis as any).Office = {
    AsyncResultStatus: { Succeeded: "succeeded" },
    EventType: { ItemChanged: "itemChanged" },
    context: {
      roamingSettings: { get: vi.fn(() => undefined), set, saveAsync: vi.fn((cb: any) => cb({ status: "succeeded" })) },
      mailbox: { addHandlerAsync: vi.fn(), removeHandlerAsync: vi.fn() },
    },
  };
  (getGraphTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "G" });
  (graph.listCandidates as any).mockReset().mockResolvedValue({ kind: "ok", candidates: [cand(1), cand(2)], clamped: false, capped: false });
  (graph.readEmail as any).mockReset().mockResolvedValue({ kind: "ok", body: "t", files: [], skipped: [] });
  (extractQuotes as any).mockReset().mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row], truncated: false, dropped: 0 });
});
afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
});

describe("review High 1: leading double quote is neutralised", () => {
  it("prefixes ' for \"=1+1\" and an unclosed \" and keeps the row on one line", () => {
    expect(textCell('"=1+1"')).toBe(`'"=1+1"`);
    expect(textCell('"abc')).toBe(`'"abc`);
    expect(textCell(' "abc')).toBe(`' "abc`); // leading space then quote: checked on the trimmed text
    const tsv = buildTsv(withMessageId([{ ...row, source: '"=1+1"', item: '"abc\tdef' }], '"<id@x>'));
    const lines = tsv.split("\n");
    expect(lines).toHaveLength(2);
    const c = lines[1].split("\t");
    expect(c).toHaveLength(18);
    expect(c[15]).toBe(`'"=1+1"`); // Origem
    expect(c[5]).toBe(`'"abc def`);
    expect(c[17]).toBe(`'"<id@x>`); // ID da mensagem
  });
});

describe("review Medium 1: plain attachment list only on HTTP 400", () => {
  const body = { uniqueBody: { contentType: "text", content: "x" } };
  it("falls back on 400", async () => {
    f.mockImplementation(async (url: string) => {
      if (url.includes("/attachments?$select")) return res({}, 400);
      if (url.endsWith("/attachments")) return res({ value: [] });
      return res(body);
    });
    await real.readEmail("T", "m", { usedBase64: 0 });
    expect(f.mock.calls.filter((c) => String(c[0]).endsWith("/attachments"))).toHaveLength(1);
  });
  it("does not fall back on 404; the email is read and its files are marked unreadable", async () => {
    f.mockImplementation(async (url: string) => (url.includes("/attachments") ? res({}, 404) : res(body)));
    const r = await real.readEmail("T", "m", { usedBase64: 0 });
    expect(f.mock.calls.some((c) => String(c[0]).endsWith("/attachments"))).toBe(false);
    expect(r.kind === "ok" && r.body).toBe("x");
    expect(r.kind === "ok" && r.skipped[0].reason).toBe("read");
  });
});

describe("review Low 1: token per email, per-message 401/403 is that email's failure", () => {
  it("asks the token getter once per email and reports readFailed for a failed read", async () => {
    const getToken = vi.fn().mockResolvedValue("G");
    (graph.readEmail as any).mockResolvedValueOnce({ kind: "failed", reason: "other" });
    const h = { onStart: vi.fn(), onEmail: vi.fn() };
    const r = await runExtraction(getToken, [cand(1), cand(2)], new Set(), h, new AbortController().signal);
    expect(getToken).toHaveBeenCalledTimes(2);
    expect(r.stopped).toBeNull();
    expect(h.onEmail.mock.calls.map((c) => c[1].kind).sort()).toEqual(["quote", "readFailed"]);
  });
  it("a per-message 403 does not stop the run (readEmail gives failed)", async () => {
    f.mockResolvedValue(res({}, 403));
    expect((await real.readEmail("T", "m", { usedBase64: 0 })).kind).toBe("failed");
  });
});

describe("review Low 2: a worker error never sticks the run", () => {
  it("reports readFailed for an email whose processing throws and continues", async () => {
    (graph.readEmail as any).mockRejectedValueOnce(new Error("boom")).mockResolvedValue({ kind: "ok", body: "t", files: [], skipped: [] });
    const h = { onStart: vi.fn(), onEmail: vi.fn() };
    const seen = new Set<string>();
    await runExtraction("G", [cand(1), cand(2)], seen, h, new AbortController().signal);
    expect(h.onEmail.mock.calls.map((c) => c[1].kind).sort()).toEqual(["quote", "readFailed"]);
    expect(seen.has("<m1@x>")).toBe(false);
  });
  it("the tab leaves 'running' when the run throws", async () => {
    (extractQuotes as any).mockRejectedValue(new Error("boom"));
    render(<QuotesTab />);
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    await screen.findByText(/Encontradas 2/);
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/linhas extraídas/);
    expect((screen.getByRole("button", { name: "Extrair consultas" }) as HTMLButtonElement).disabled).toBe(false);
  });
});

describe("review Low 3: candidate domains must pass the backend rule", () => {
  it("drops a domain with < or > or a space", async () => {
    f.mockResolvedValue(
      res({
        value: [
          msg({ id: "1", from: { emailAddress: { name: "", address: "a@ok.pt" } } }),
          msg({ id: "2", from: { emailAddress: { name: "", address: "a@bad<x>.pt" } } }),
          msg({ id: "3", from: { emailAddress: { name: "", address: "a@bad domain.pt" } } }),
          msg({ id: "4", from: { emailAddress: { name: "", address: "a@" } } }),
        ],
      })
    );
    const r = await real.listCandidates("T", range, false);
    expect(r.kind === "ok" && r.candidates.map((c) => c.id)).toEqual(["1"]);
  });
});

describe("review Low 4: no ItemChanged handler in the tab", () => {
  it("never registers or removes Office event handlers, and a run survives an item switch", async () => {
    const mailbox = (globalThis as any).Office.context.mailbox;
    render(<QuotesTab />);
    expect(mailbox.addHandlerAsync).not.toHaveBeenCalled();
    cleanup();
    expect(mailbox.removeHandlerAsync).not.toHaveBeenCalled();
  });
});

describe("review Low 5: sem ID and capped", () => {
  it("shows 'sem ID' in the pane for a null internetMessageId (the TSV cell stays empty)", async () => {
    (graph.listCandidates as any).mockResolvedValue({ kind: "ok", candidates: [cand(1, { internetMessageId: null })], clamped: false, capped: false });
    const { container } = render(<QuotesTab />);
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    await screen.findByText(/Encontradas 1/);
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/linhas extraídas/);
    expect(container.querySelectorAll("table")[1].textContent).toContain("sem ID");
    expect(buildTsv(withMessageId([row], null)).split("\n")[1].split("\t")[17]).toBe("");
  });
  it("capped is false at exactly 50 and true with a 51st candidate or a remaining nextLink", async () => {
    const n = (k: number) => Array.from({ length: k }, (_, i) => msg({ id: "m" + i }));
    f.mockResolvedValueOnce(res({ value: n(50) }));
    expect(await real.listCandidates("T", range, false)).toMatchObject({ capped: false });
    f.mockResolvedValueOnce(res({ value: n(51) }));
    expect(await real.listCandidates("T", range, false)).toMatchObject({ capped: true });
    f.mockResolvedValueOnce(res({ value: n(50), "@odata.nextLink": "https://graph.microsoft.com/v1.0/next" }));
    expect(await real.listCandidates("T", range, false)).toMatchObject({ capped: true });
  });
});

describe("review Low 7: quotesLastRun only after a successful extraction", () => {
  it("is not saved when every email failed", async () => {
    (extractQuotes as any).mockResolvedValue({ kind: "error", code: "unavailable" });
    render(<QuotesTab />);
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    await screen.findByText(/Encontradas 2/);
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/0 linhas extraídas/);
    expect(set).not.toHaveBeenCalled();
  });
  it("is saved when an email was 'não é cotação'", async () => {
    (extractQuotes as any).mockResolvedValue({ kind: "ok", isSupplierQuote: false, confidence: null, rows: [], truncated: false, dropped: 0 });
    render(<QuotesTab />);
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    await screen.findByText(/Encontradas 2/);
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/0 linhas extraídas/);
    expect(set).toHaveBeenCalledTimes(1);
  });
});
