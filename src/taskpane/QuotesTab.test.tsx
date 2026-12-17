import * as React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, fireEvent, render, screen, waitFor } from "@testing-library/react";

vi.mock("./graph", async (orig) => ({
  ...(await orig<typeof import("./graph")>()),
  getGraphTokenSilent: vi.fn(),
  requestGraphConsent: vi.fn(),
}));
vi.mock("./auth", () => ({ getTokenSilent: vi.fn() }));
vi.mock("./quotesGraph", async (orig) => ({
  ...(await orig<typeof import("./quotesGraph")>()),
  listCandidates: vi.fn(),
  readEmail: vi.fn(),
}));
vi.mock("./quotesClient", () => ({ extractQuotes: vi.fn() }));
import { getGraphTokenSilent, requestGraphConsent, QUOTES_MAIL_SCOPES } from "./graph";
import { extractQuotes } from "./quotesClient";
import { listCandidates, readEmail } from "./quotesGraph";
import QuotesTab from "./QuotesTab";

const cand = (i: number, o: Record<string, unknown> = {}) => ({
  id: "g" + i,
  internetMessageId: `<m${i}@x>`,
  receivedDate: "2026-12-10",
  subject: `Assunto ${i}`,
  fromName: "Rui",
  fromDomain: "forn.pt",
  hasAttachments: i % 2 === 0,
  ...o,
});
const row = (o: Record<string, unknown> = {}) => ({
  receivedDate: "2026-12-10",
  source: "<b>Assunto</b> (2026-12-10)",
  coordinator: null,
  supplier: '=HYPERLINK("http://evil","x")',
  supplierContact: null,
  reference: null,
  item: "-2+3",
  quantity: 2,
  unit: "un",
  unitPrice: 10,
  lineTotal: 30,
  currency: "EUR",
  vatIncluded: "sim",
  deliveryTime: null,
  validity: null,
  conditions: null,
  confidence: "media",
  ...o,
});
let saveAsync: ReturnType<typeof vi.fn>;
let set: ReturnType<typeof vi.fn>;
beforeEach(() => {
  set = vi.fn();
  saveAsync = vi.fn((cb: any) => cb({ status: "succeeded" }));
  (globalThis as any).Office = {
    AsyncResultStatus: { Succeeded: "succeeded" },
    EventType: { ItemChanged: "itemChanged" },
    context: { roamingSettings: { get: vi.fn(() => undefined), set, saveAsync }, mailbox: {} },
  };
  (getGraphTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "GRAPH" });
  (requestGraphConsent as any).mockReset();
  (listCandidates as any).mockReset().mockResolvedValue({ kind: "ok", candidates: [cand(1), cand(2)], clamped: false, capped: false });
  (readEmail as any).mockReset().mockResolvedValue({ kind: "ok", body: "texto", files: [], skipped: [{ name: "foto.png", reason: "type" }] });
  (extractQuotes as any).mockReset().mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row()] });
  Object.defineProperty(navigator, "clipboard", { value: { writeText: vi.fn().mockResolvedValue(undefined) }, configurable: true });
});
afterEach(cleanup);

const search = async () => {
  fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
  await screen.findByText(/Encontradas 2 mensagens/);
};

describe("QuotesTab (F-014/AC-3, AC-4, AC-5, AC-20, AC-22)", () => {
  it("shows the OpenAI notice before any click", () => {
    render(<QuotesTab />);
    expect(screen.getByText(/enviados à OpenAI/)).toBeTruthy();
  });

  it("lists candidates with all ticked, sends nothing to the backend before Extrair (AC-4)", async () => {
    render(<QuotesTab />);
    await search();
    expect(getGraphTokenSilent).toHaveBeenCalledWith(QUOTES_MAIL_SCOPES);
    for (const cb of screen.getAllByRole("checkbox", { name: /Selecionar/ })) expect((cb as HTMLInputElement).checked).toBe(true);
    expect(readEmail).not.toHaveBeenCalled();
    expect(extractQuotes).not.toHaveBeenCalled();
    expect(screen.getByText("Assunto 1")).toBeTruthy();
  });

  it("an unticked email makes no body, attachment or backend request", async () => {
    render(<QuotesTab />);
    await search();
    fireEvent.click(screen.getByRole("checkbox", { name: "Selecionar: Assunto 2" }));
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/linhas extraídas/);
    expect(readEmail).toHaveBeenCalledTimes(1);
    expect((readEmail as any).mock.calls[0][1]).toBe("g1");
    expect(extractQuotes).toHaveBeenCalledTimes(1);
  });

  it("renders rows as text in a real table, with média, verificar and the skipped attachment line", async () => {
    (extractQuotes as any).mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row({ lineTotal: 99 })] });
    const { container } = render(<QuotesTab />);
    await search();
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/linhas extraídas/);
    const tables = container.querySelectorAll("table");
    expect(tables).toHaveLength(2);
    const results = tables[1];
    expect(Array.from(results.querySelectorAll("th"))).toHaveLength(18);
    expect(results.textContent).toContain("média · verificar");
    expect(results.textContent).toContain("<b>Assunto</b>"); // text, not markup
    expect(results.querySelector("b")).toBeNull();
    expect(results.querySelector("a")).toBeNull();
    expect(screen.getAllByText("Anexo ignorado: foto.png (tipo não suportado).").length).toBeGreaterThan(0);
    expect(screen.getByText(/2 linhas extraídas de 2 e-mails\./)).toBeTruthy();
    expect(container.innerHTML).not.toMatch(/<script/i);
  });

  it("shows the truncated and dropped lines per email", async () => {
    (extractQuotes as any).mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row()], truncated: true, dropped: 2 });
    render(<QuotesTab />);
    await search();
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/linhas extraídas/);
    expect(screen.getAllByText("Lista cortada a 60 linhas.").length).toBe(2);
    expect(screen.getAllByText("2 linhas ignoradas (conteúdo inválido).").length).toBe(2);
  });

  it("saves one quotesLastRun timestamp after a successful run", async () => {
    render(<QuotesTab />);
    await search();
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/linhas extraídas/);
    expect(set).toHaveBeenCalledTimes(1);
    expect(set.mock.calls[0][0]).toBe("quotesLastRun");
    expect(new Date(set.mock.calls[0][1]).toISOString()).toBe(set.mock.calls[0][1]);
    expect(saveAsync).toHaveBeenCalled();
  });

  it("copies the TSV with the neutralised cells; falls back to visible text when the clipboard fails", async () => {
    render(<QuotesTab />);
    await search();
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/linhas extraídas/);
    fireEvent.click(screen.getByRole("button", { name: "Copiar para Excel" }));
    await screen.findByText("Copiado");
    const text = (navigator.clipboard.writeText as any).mock.calls[0][0] as string;
    expect(text.split("\n")[0].split("\t")).toHaveLength(18);
    expect(text).toContain(`'=HYPERLINK("http://evil","x")`);
    expect(text).toContain("'-2+3");

    (navigator.clipboard.writeText as any).mockRejectedValueOnce(new Error("no"));
    fireEvent.click(screen.getByRole("button", { name: "Copiar para Excel" }));
    await screen.findByText(/Não foi possível copiar/);
    expect((screen.getByLabelText("Texto para copiar") as HTMLTextAreaElement).value).toContain("Data de receção");
    Object.defineProperty(navigator, "clipboard", { value: undefined, configurable: true });
    fireEvent.click(screen.getByRole("button", { name: "Copiar para Excel" }));
    await waitFor(() => expect(screen.getByLabelText("Texto para copiar")).toBeTruthy());
  });

  it("interaction_required shows the line and Autorizar; the popup starts only from that click (AC-5)", async () => {
    (getGraphTokenSilent as any).mockResolvedValue({ kind: "needConsent" });
    (requestGraphConsent as any).mockResolvedValue({ kind: "token", token: "G" });
    render(<QuotesTab />);
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    await screen.findByText("Sem acesso ao correio: autorize a leitura.");
    expect(requestGraphConsent).not.toHaveBeenCalled();
    expect(listCandidates).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole("button", { name: "Autorizar" }));
    await screen.findByText(/Tente outra vez|tente outra vez/i);
    expect(requestGraphConsent).toHaveBeenCalledTimes(1);
    expect(requestGraphConsent).toHaveBeenCalledWith(QUOTES_MAIL_SCOPES);
    expect(listCandidates).not.toHaveBeenCalled(); // starts nothing
  });

  it("each Graph failure gives one fixed status line without codes or ids", async () => {
    render(<QuotesTab />);
    for (const [reason, text] of [
      ["throttled", /aguardar/],
      ["server", /não respondeu/],
      ["network", /Sem ligação/],
      ["timeout", /demorou/],
      ["badbody", /inesperada/],
    ] as const) {
      (listCandidates as any).mockResolvedValueOnce({ kind: "failed", reason, status: 503 });
      fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
      const line = await screen.findByText(text);
      expect(line.getAttribute("role")).toBe("status");
      expect(line.textContent).not.toMatch(/\d{3}/);
    }
    expect(screen.getByRole("button", { name: "Procurar consultas" })).toBeTruthy(); // still usable
  });

  it("stops with one line on a daily cap and keeps rows already extracted", async () => {
    (listCandidates as any).mockResolvedValue({ kind: "ok", candidates: [cand(1), cand(2), cand(3), cand(4)], clamped: false, capped: false });
    (extractQuotes as any)
      .mockResolvedValueOnce({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row()] })
      .mockResolvedValue({ kind: "error", code: "cap" });
    const { container } = render(<QuotesTab />);
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    await screen.findByText(/Encontradas 4/);
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/limite diário de extrações/);
    expect(container.querySelectorAll("table")).toHaveLength(2); // candidates + the rows already extracted
  });

  it("Cancelar aborts the in-flight reads and late responses never reach the table", async () => {
    let signal: AbortSignal | undefined;
    let resolveRead: (v: unknown) => void = () => undefined;
    (readEmail as any).mockImplementation((_t: string, _id: string, _b: unknown, s: AbortSignal) => {
      signal = s;
      return new Promise((r) => (resolveRead = r));
    });
    const { container } = render(<QuotesTab />);
    await search();
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/A processar/);
    fireEvent.click(screen.getByRole("button", { name: "Cancelar" }));
    expect(signal?.aborted).toBe(true);
    await act(async () => resolveRead({ kind: "ok", body: "x", files: [], skipped: [] }));
    expect(extractQuotes).not.toHaveBeenCalled();
    expect(container.querySelectorAll("table")).toHaveLength(1);
    expect(screen.getByText("Extração cancelada.")).toBeTruthy();
    expect(set).not.toHaveBeenCalled();
  });

  it("aborts when the tab is left", async () => {
    let signal: AbortSignal | undefined;
    (readEmail as any).mockImplementation((_t: string, _id: string, _b: unknown, s: AbortSignal) => {
      signal = s;
      return new Promise(() => undefined);
    });
    const { rerender } = render(<QuotesTab active />);
    await search();
    fireEvent.click(screen.getByRole("button", { name: "Extrair consultas" }));
    await screen.findByText(/A processar/);
    rerender(<QuotesTab active={false} />);
    expect(signal?.aborted).toBe(true);
  });

  it("changing 'Incluir todos os externos' passes the flag to the next search", async () => {
    render(<QuotesTab />);
    fireEvent.click(screen.getByRole("checkbox", { name: "Incluir todos os externos" }));
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    await screen.findByText(/Encontradas 2/);
    expect((listCandidates as any).mock.calls[0][2]).toBe(true);
  });

  it("rejects an invalid date range without a request", () => {
    render(<QuotesTab />);
    fireEvent.change(screen.getByLabelText("De"), { target: { value: "2026-12-20" } });
    fireEvent.change(screen.getByLabelText("Até"), { target: { value: "2026-12-01" } });
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    expect(screen.getByText("Escolha datas válidas.")).toBeTruthy();
    expect(listCandidates).not.toHaveBeenCalled();
  });
});
