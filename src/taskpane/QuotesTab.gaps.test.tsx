import * as React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, fireEvent, render, screen } from "@testing-library/react";

// QA (independent) for F-014 Consultas tab: states not covered by QuotesTab.test.tsx. Graph, auth and backend are mocked.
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
import { getGraphTokenSilent } from "./graph";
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
  hasAttachments: true,
  ...o,
});
const row = (o: Record<string, unknown> = {}) => ({
  receivedDate: "2026-12-10",
  source: "Assunto (2026-12-10)",
  coordinator: null,
  supplier: "Forn",
  supplierContact: null,
  reference: null,
  item: "Tubo",
  quantity: 1,
  unit: "un",
  unitPrice: 1234.5,
  lineTotal: 1234.5,
  currency: "EUR",
  vatIncluded: "sim",
  deliveryTime: null,
  validity: null,
  conditions: null,
  confidence: "alta",
  ...o,
});
const okList = (candidates: unknown[], extra: Record<string, unknown> = {}) => ({
  kind: "ok",
  candidates,
  clamped: false,
  capped: false,
  ...extra,
});
const okRead = { kind: "ok", body: "texto", files: [], skipped: [] };

let mailbox: {
  addHandlerAsync: ReturnType<typeof vi.fn>;
  removeHandlerAsync: ReturnType<typeof vi.fn>;
};
beforeEach(() => {
  mailbox = {
    addHandlerAsync: vi.fn(),
    removeHandlerAsync: vi.fn(),
  };
  (globalThis as any).Office = {
    AsyncResultStatus: { Succeeded: "succeeded" },
    EventType: { ItemChanged: "itemChanged" },
    context: {
      roamingSettings: { get: vi.fn(() => undefined), set: vi.fn(), saveAsync: vi.fn() },
      mailbox,
    },
  };
  (getGraphTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "GRAPH" });
  (listCandidates as any).mockReset().mockResolvedValue(okList([cand(1), cand(2)]));
  (readEmail as any).mockReset().mockResolvedValue(okRead);
  (extractQuotes as any)
    .mockReset()
    .mockResolvedValue({ kind: "ok", isSupplierQuote: true, confidence: "alta", rows: [row()] });
  Object.defineProperty(navigator, "clipboard", {
    value: { writeText: vi.fn().mockResolvedValue(undefined) },
    configurable: true,
  });
});
afterEach(cleanup);

const search = async () => {
  fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
  await screen.findByText(/Encontradas|Não foram encontradas/);
};
const extractButton = () =>
  screen.queryByRole("button", { name: "Extrair consultas" }) as HTMLButtonElement | null;

describe("QuotesTab gaps (F-014/AC-3, AC-5, AC-9, AC-20, AC-21, AC-22)", () => {
  it("no candidates: one line with the range and no table and no Extrair button (edge case: no candidates)", async () => {
    (listCandidates as any).mockResolvedValue(okList([]));
    const { container } = render(<QuotesTab />);
    await search();
    expect(screen.getByText("Não foram encontradas mensagens neste intervalo.")).toBeTruthy();
    expect(container.querySelectorAll("table")).toHaveLength(0);
    expect(extractButton()).toBeNull();
  });

  it("all candidates unticked: Extrair is disabled and no body, attachment or backend request is made", async () => {
    render(<QuotesTab />);
    await search();
    fireEvent.click(screen.getByRole("checkbox", { name: "Selecionar: Assunto 1" }));
    fireEvent.click(screen.getByRole("checkbox", { name: "Selecionar: Assunto 2" }));
    expect(extractButton()?.disabled).toBe(true);
    expect(readEmail).not.toHaveBeenCalled();
    expect(extractQuotes).not.toHaveBeenCalled();
  });

  it("an email with no text and no files: status line, no backend call, no rows table (edge case)", async () => {
    (listCandidates as any).mockResolvedValue(okList([cand(1)]));
    (readEmail as any).mockResolvedValue({ kind: "ok", body: "", files: [], skipped: [] });
    const { container } = render(<QuotesTab />);
    await search();
    fireEvent.click(extractButton()!);
    await screen.findByText(/sem texto nem anexos/);
    expect(extractQuotes).not.toHaveBeenCalled();
    expect(container.querySelectorAll("table")).toHaveLength(1); // candidates only
    expect(await screen.findByText("0 linhas extraídas de 0 e-mails.")).toBeTruthy();
  });

  it("the date range clamp (31 days) and the 50-message cap each show their visible line (AC-3)", async () => {
    (listCandidates as any).mockResolvedValue(
      okList([cand(1), cand(2)], { clamped: true, capped: true })
    );
    render(<QuotesTab />);
    await search();
    expect(screen.getByText(/O intervalo foi reduzido para 31 dias\./)).toBeTruthy();
    expect(screen.getByText(/Mostradas as primeiras 50 mensagens\./)).toBeTruthy();
  });

  it("a hostile date value never reaches the query: invalid range, no request (AC-2)", () => {
    render(<QuotesTab />);
    fireEvent.change(screen.getByLabelText("De"), { target: { value: "2026-12-01&$top=999" } });
    fireEvent.click(screen.getByRole("button", { name: "Procurar consultas" }));
    expect(screen.getByText("Escolha datas válidas.")).toBeTruthy();
    expect(listCandidates).not.toHaveBeenCalled();
  });

  it.each([
    ["unauthorized", "A sessão expirou. Inicie sessão novamente."],
    ["not_allowed", "Esta conta não tem acesso à extração de consultas."],
    ["disabled", "A extração está temporariamente desligada."],
    ["not_configured", "A extração ainda não está configurada."],
  ])(
    "backend stop %s: one visible line, no further extraction starts (AC-21)",
    async (code, text) => {
      (listCandidates as any).mockResolvedValue(okList([cand(1), cand(2), cand(3)]));
      (extractQuotes as any).mockResolvedValue({ kind: "error", code });
      render(<QuotesTab />);
      await search();
      fireEvent.click(extractButton()!);
      expect(await screen.findByText(text)).toBeTruthy();
      const calls = (extractQuotes as any).mock.calls.length;
      await new Promise((r) => setTimeout(r, 20));
      expect((extractQuotes as any).mock.calls.length).toBe(calls); // nothing new starts after the stop
    }
  );

  it("the Graph token is gone in the middle of a run (consent revoked): the run stops and offers Autorizar (AC-5, AC-21)", async () => {
    // search and the run's own token call succeed; each email's token call then needs consent
    (getGraphTokenSilent as any)
      .mockReset()
      .mockResolvedValueOnce({ kind: "token", token: "GRAPH" })
      .mockResolvedValueOnce({ kind: "token", token: "GRAPH" })
      .mockResolvedValue({ kind: "needConsent" });
    render(<QuotesTab />);
    await search();
    fireEvent.click(extractButton()!);
    expect(await screen.findByText("Sem acesso ao correio: autorize a leitura.")).toBeTruthy();
    expect(screen.getByRole("button", { name: "Autorizar" })).toBeTruthy();
    expect(readEmail).not.toHaveBeenCalled();
    expect(extractQuotes).not.toHaveBeenCalled();
  });

  it.each([
    ["payload", /Não foi possível extrair \(este e-mail não foi aceite\)/],
    ["unavailable", /Não foi possível extrair \(serviço indisponível\)/],
  ])(
    "a per-email %s error marks only that email and the run goes on (AC-21)",
    async (code, text) => {
      (extractQuotes as any).mockResolvedValueOnce({ kind: "error", code }).mockResolvedValue({
        kind: "ok",
        isSupplierQuote: true,
        confidence: "alta",
        rows: [row()],
      });
      render(<QuotesTab />);
      await search();
      fireEvent.click(extractButton()!);
      expect(await screen.findByText(text)).toBeTruthy();
      expect(await screen.findByText("1 linhas extraídas de 1 e-mails.")).toBeTruthy();
      expect(extractQuotes).toHaveBeenCalledTimes(2);
    }
  );

  it("the results show 1234,5 (decimal comma) on screen and in the copied TSV, with no thousands separator (Q-2)", async () => {
    (extractQuotes as any).mockResolvedValue({
      kind: "ok",
      isSupplierQuote: true,
      confidence: "alta",
      rows: [row({ unitPrice: 1234567.5, lineTotal: 1234567.5 })],
    });
    const { container } = render(<QuotesTab />);
    await search();
    fireEvent.click(extractButton()!);
    await screen.findByText(/linhas extraídas/);
    const results = container.querySelectorAll("table")[1];
    expect(results.textContent).toContain("1234567,5");
    expect(results.textContent).not.toMatch(/1\.234|1,234/);
    fireEvent.click(screen.getByRole("button", { name: "Copiar para Excel" }));
    await screen.findByText("Copiado");
    const text = (navigator.clipboard.writeText as any).mock.calls[0][0] as string;
    const cells = text.split("\n")[1].split("\t");
    expect(cells[8]).toBe("1234567,5");
    expect(cells[9]).toBe("1234567,5");
  });

  it("the copied TSV never contains a live formula cell, checked on every column (AC-23)", async () => {
    (listCandidates as any).mockResolvedValue(okList([cand(1)]));
    (extractQuotes as any).mockResolvedValue({
      kind: "ok",
      isSupplierQuote: true,
      confidence: "alta",
      rows: [row({ supplier: "=1+1", item: "-2+3", source: "+SUM(A1)", unit: "@x", quantity: -2 })],
    });
    render(<QuotesTab />);
    await search();
    fireEvent.click(extractButton()!);
    await screen.findByText(/linhas extraídas/);
    fireEvent.click(screen.getByRole("button", { name: "Copiar para Excel" }));
    await screen.findByText("Copiado");
    const lines = ((navigator.clipboard.writeText as any).mock.calls[0][0] as string).split("\n");
    expect(lines).toHaveLength(2);
    for (const cell of lines[1].split("\t")) {
      if (/^[=+\-@]/.test(cell)) expect(cell).toMatch(/^-?\d+(,\d+)?$/);
    }
  });

  // Approved change (review Low 4): the tab has no ItemChanged handler and a run survives an item switch.
  // AC-9 of the spec still says "switching items aborts"; the spec needs amending to match (orchestrator, not QA).
  it("registers no Office handler and a run survives an item switch (approved behaviour)", async () => {
    (readEmail as any).mockImplementation(
      () => new Promise((r) => setTimeout(() => r(okRead), 20))
    );
    render(<QuotesTab />);
    await search();
    fireEvent.click(extractButton()!);
    await screen.findByText(/A processar/);
    expect(mailbox.addHandlerAsync).not.toHaveBeenCalled();
    expect(await screen.findByText("2 linhas extraídas de 2 e-mails.")).toBeTruthy();
    expect(extractQuotes).toHaveBeenCalledTimes(2);
  });
});
