/* global globalThis, setTimeout, document */
import * as React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, fireEvent, render, screen, waitFor } from "@testing-library/react";

const flags = vi.hoisted(() => ({ on: true }));
vi.mock("./config", async (orig) => {
  const m: any = await orig();
  return {
    ...m,
    get STYLE_AVAILABLE() {
      return flags.on;
    },
  };
});
vi.mock("./BackendStatus", () => ({ default: () => <div>stub</div> }));
vi.mock("./auth", () => ({
  getTokenSilent: vi.fn(),
  getApp: vi.fn(),
  isNaaSupported: () => true,
  signIn: vi.fn(),
}));
vi.mock("./graph", async (orig) => ({
  ...(await orig<any>()),
  getGraphTokenSilent: vi.fn(),
  requestGraphConsent: vi.fn(),
}));
import App from "./App";
import { getTokenSilent } from "./auth";
import { ANALYZE_URL } from "./config";
import { getGraphTokenSilent } from "./graph";
import { isValidStyleText, normalizeStyleText, readActiveStyle, readStyle } from "./prefs";
import { minimizeSample } from "./sentGraph";
import { strings } from "./strings";
import { allowRelearn, maybeLearn, resetStyleSession } from "./styleLearner";

const NOW = new Date("2026-12-21T10:00:00Z");
const STYLE = "Tratamento por tu, frases curtas.";
const LEARNED = "Estilo aprendido novo.";
const SENT = "https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages";
type Cb = (r: { status: string; value?: any }) => void;
let store: Record<string, any>;
let saveFails: (n: number) => boolean; // by save number
let saveCount: number;
let fetchMock: ReturnType<typeof vi.fn>;
let bodyText: string;

const json = (status: number, body: unknown) => ({
  ok: status < 300,
  status,
  json: async () => body,
});
const route = () =>
  fetchMock.mockImplementation(async (url: string, init: any) => {
    if (url === ANALYZE_URL) {
      const b = JSON.parse(init.body);
      return json(
        200,
        b.action === "style"
          ? { ok: true, action: "style", style: LEARNED }
          : { ok: true, action: "reply", reply: "Bom dia Ana" }
      );
    }
    if (url.startsWith(SENT))
      return json(200, {
        value: [1, 2, 3].map((i) => ({ id: `m${i}`, subject: `RE: x${i}`, isDraft: false })),
      });
    return json(200, { uniqueBody: { contentType: "text", content: bodyText } });
  });
const setOffice = (item: unknown) => {
  (globalThis as any).Office = {
    CoercionType: { Text: "text" },
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    EventType: { ItemChanged: "itemChanged" },
    context: {
      requirements: { isSetSupported: vi.fn(() => true) },
      roamingSettings: {
        get: (k: string) => store[k],
        set: (k: string, v: unknown) => {
          store[k] = JSON.parse(JSON.stringify(v));
        },
        remove: (k: string) => {
          delete store[k];
        },
        saveAsync: (cb: Cb) => cb({ status: saveFails(++saveCount) ? "failed" : "succeeded" }),
      },
      mailbox: { item, addHandlerAsync: vi.fn(), removeHandlerAsync: vi.fn() },
    },
  };
};
const readItem = () => ({
  subject: "Assunto",
  from: { displayName: "Ana", emailAddress: "ana@exemplo.pt" },
  dateTimeCreated: new Date(2026, 0, 2),
  body: { getAsync: (_t: string, cb: Cb) => cb({ status: "succeeded", value: "corpo do e-mail" }) },
  displayReplyFormAsync: vi.fn(),
  displayReplyForm: vi.fn(),
});
const composeItem = () => ({
  subject: { getAsync: (cb: Cb) => cb({ status: "succeeded", value: "RE: x" }) },
  body: {
    getAsync: (_t: string, cb: Cb) => cb({ status: "succeeded", value: "rascunho" }),
    getTypeAsync: (cb: Cb) => cb({ status: "succeeded", value: "html" }),
  },
});
const click = async (name: string) => {
  await act(async () => {
    fireEvent.click(screen.getByRole("button", { name }));
  });
};
const tab = (name: string) => fireEvent.click(screen.getByRole("tab", { name }));
const analyzeBodies = () =>
  fetchMock.mock.calls.filter((c) => c[0] === ANALYZE_URL).map((c) => JSON.parse(c[1].body));
const OLD = "2020-01-01T00:00:00Z";
const withStyle = (o: object = {}) => {
  store.replyStyle = { text: STYLE, on: true, edited: false, notified: true, learnedAt: OLD, ...o };
};

beforeEach(() => {
  flags.on = true;
  store = {};
  saveFails = () => false;
  saveCount = 0;
  bodyText = "Bom dia, segue o ponto de situação, obrigado.";
  resetStyleSession();
  fetchMock = vi.fn();
  vi.stubGlobal("fetch", fetchMock);
  route();
  (getTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "TOK" });
  (getGraphTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "GTOK" });
  setOffice(readItem());
});
afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
});

describe("M1: a failed save never takes effect in memory", () => {
  it("a failed learned save leaves no style: the next reply carries none and nothing is notified", async () => {
    saveFails = (n) => n === 2; // 1 = lastTry, 2 = the learned style
    await maybeLearn(NOW);
    expect(store.replyStyle.text).toBeUndefined();
    expect(readActiveStyle()).toBeUndefined();
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    expect(analyzeBodies()[0]).not.toHaveProperty("style");
    expect(screen.queryByText(strings.styleFirstLearned)).toBeNull();
    expect(store.replyStyle.notified).toBe(false);
  });
  it("a failed switch and a failed Guardar leave the stored value unchanged", async () => {
    withStyle();
    render(<App />);
    tab("Resposta");
    saveFails = () => true;
    await act(
      async () => void fireEvent.click(screen.getByRole("switch", { name: strings.styleToggle }))
    );
    expect(store.replyStyle.on).toBe(true);
    fireEvent.change(screen.getByLabelText(strings.styleTextLabel), { target: { value: "Novo" } });
    await click(strings.styleSave);
    expect(store.replyStyle.text).toBe(STYLE);
    expect(store.replyStyle.edited).toBe(false);
    expect(readActiveStyle()).toBe(STYLE);
  });
  it("restores an absent key with remove", async () => {
    saveFails = () => true;
    const { saveStyle } = await import("./prefs");
    expect(await saveStyle({ on: true, edited: false, notified: false })).toBe(false);
    expect("replyStyle" in store).toBe(false);
  });
});

describe("M2 and L1: the one-time line is not lost", () => {
  it("a run started from compose leaves notified false; the read-pane card shows the line later and stores true", async () => {
    store.replyStyle = { on: true, edited: false, notified: false };
    setOffice(composeItem());
    const first = render(<App />);
    await click("Sugerir resposta");
    await waitFor(() => expect(store.replyStyle.text).toBe(LEARNED));
    expect(store.replyStyle.notified).toBe(false);
    first.unmount();
    cleanup();
    resetStyleSession();
    setOffice(readItem());
    render(<App />);
    expect(screen.queryByText(strings.styleFirstLearned)).toBeNull(); // not on the Resumo tab
    tab("Resposta");
    await waitFor(() => expect(screen.getByText(strings.styleFirstLearned)).toBeTruthy());
    expect(screen.getByText(strings.styleFirstLearned).getAttribute("role")).toBe("status");
    await waitFor(() => expect(store.replyStyle.notified).toBe(true));
  });
  it("the status region exists while the card is hidden, and the line shows once the style is learned", async () => {
    render(<App />);
    tab("Resposta");
    expect(screen.queryByText(strings.styleTitle)).toBeNull();
    await click("Sugerir resposta");
    await waitFor(() => expect(screen.getByText(strings.styleFirstLearned)).toBeTruthy());
    expect(store.replyStyle.notified).toBe(true);
  });
});

describe("M3: samples are minimised", () => {
  it("cuts at the quoted header or separator, masks addresses, links and long digit runs", () => {
    const base = "Bom dia, confirmo a entrega.";
    for (const sep of [
      "De: Ana Silva <ana@x.pt>",
      "From: Ana",
      "Enviado: segunda",
      "Sent: Monday",
      "Para: rui",
      "To: rui",
      "Cc: rui",
      "Assunto: x",
      "Subject: x",
      "-----Original Message-----",
      "-----Mensagem original-----",
      "________________",
    ])
      expect(minimizeSample(`${base}\n${sep}\ncitado secreto`), sep).toBe(base);
    expect(
      minimizeSample("Escreva para ana@empresa.pt ou veja https://x.example/a?b=1 e www.y.pt/z.")
    ).toBe("Escreva para […] ou veja […] e […]");
    expect(
      minimizeSample("Ligue 912 345 678, IBAN PT50 0002 0123 1234 5678 9015 4; ref 12345")
    ).toBe("Ligue […], IBAN PT[…]; ref 12345");
  });
  it("AC-13 body level: the backend body holds none of the hostile content and short remains are skipped", async () => {
    bodyText = [
      "Bom dia, segue o ponto de situação do projeto, obrigado.",
      "Contacto: rui@cliente.pt, +351 912 345 678, https://secreto.example/x",
      "De: Ana Silva <ana@cliente.pt>",
      "Enviado: 12 de dezembro",
      "Assunto: Contrato confidencial",
      "texto citado de terceiros",
    ].join("\n");
    await maybeLearn(NOW);
    const b = analyzeBodies().find((x) => x.action === "style")!;
    expect(b.body).toContain("Bom dia, segue o ponto de situação");
    expect(b.body).not.toMatch(/cliente\.pt|rui@|secreto|912|Ana Silva|Contrato|citado|Enviado/);
    // only a quoted header left: under 40 characters, skipped, nothing is sent
    fetchMock.mockClear();
    resetStyleSession();
    store = {};
    bodyText =
      "Ok obrigado\nDe: Ana <a@b.pt>\nmuito texto citado aqui para passar o limite de quarenta";
    await maybeLearn(NOW);
    expect(analyzeBodies().filter((x) => x.action === "style")).toHaveLength(0);
  });
});

describe("M4: text normalised like the server", () => {
  it("rejects invisible and control only text and sends the normalised text", () => {
    expect(isValidStyleText("\u200B")).toBe(false);
    expect(isValidStyleText("\u0001")).toBe(false);
    expect(isValidStyleText(" \u200B\u0001 ")).toBe(false);
    expect(normalizeStyleText("a\u200Bb\u0001c\r\nd")).toBe("ab c\nd");
    expect(isValidStyleText("ok\u200B")).toBe(true);
  });
  it("a stored text with a control character is sent normalised", async () => {
    store.replyStyle = { text: "tu\u0001frases\u200B curtas", on: true };
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    expect(analyzeBodies()[0].style).toBe("tu frases curtas");
    store.replyStyle = { text: "\u200B" };
    expect(readActiveStyle()).toBeUndefined();
  });
});

describe("L2, L3, L4, L7", () => {
  it("L2: after a confirmed Apagar the switch has focus, and the button is named Confirmar", async () => {
    withStyle();
    render(<App />);
    tab("Resposta");
    await click(strings.styleDelete);
    await click(strings.styleConfirm);
    await waitFor(() =>
      expect(document.activeElement).toBe(screen.getByRole("switch", { name: strings.styleToggle }))
    );
    expect(store.replyStyle.text).toBeUndefined();
  });
  it("L3: allowRelearn does not reset the session while a run is in flight", async () => {
    let release: (v: unknown) => void = () => {};
    (getGraphTokenSilent as any).mockImplementationOnce(() => new Promise((r) => (release = r)));
    const run = maybeLearn(NOW);
    await act(async () => void (await new Promise((r) => setTimeout(r, 5))));
    allowRelearn();
    store.replyStyle = { on: true }; // would qualify again
    await maybeLearn(NOW);
    expect(getGraphTokenSilent).toHaveBeenCalledTimes(1);
    release({ kind: "needConsent" });
    await run;
    allowRelearn(); // finished: now it resets
    store.replyStyle = { on: true };
    await maybeLearn(NOW);
    expect(getGraphTokenSilent).toHaveBeenCalledTimes(2);
  });
  it("L4: a non-boolean on, edited or notified means no style", () => {
    for (const bad of [{ on: "no" }, { edited: 1 }, { notified: null }, { on: 0 }]) {
      store.replyStyle = { text: STYLE, ...bad };
      expect(readStyle(), JSON.stringify(bad)).toEqual({
        on: true,
        edited: false,
        notified: false,
      });
    }
    store.replyStyle = { text: STYLE, on: false, edited: true, notified: true };
    expect(readStyle().text).toBe(STYLE);
  });
  it("L7: the card merges into the freshly stored value, not its old copy", async () => {
    withStyle();
    render(<App />);
    tab("Resposta");
    store.replyStyle = { ...store.replyStyle, lastTry: "2026-12-20T10:00:00.000Z" }; // changed elsewhere
    await act(
      async () => void fireEvent.click(screen.getByRole("switch", { name: strings.styleToggle }))
    );
    expect(store.replyStyle).toMatchObject({ on: false, lastTry: "2026-12-20T10:00:00.000Z" });
  });
});
