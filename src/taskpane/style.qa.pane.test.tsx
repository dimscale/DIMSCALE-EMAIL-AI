/* global globalThis, setTimeout */
// QA (F-016) added by the qa-tester: gap tests for the pane, mocked Office.js, MSAL and fetch (no live Outlook).
// A test marked it.fails documents a defect in the product code; it turns red when the defect is fixed (then drop .fails).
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
vi.mock("./BackendStatus", () => ({ default: () => <div role="status">stub</div> }));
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
import { getGraphTokenSilent, requestGraphConsent } from "./graph";
import { strings } from "./strings";
import { resetStyleSession } from "./styleLearner";

const STYLE = "Tratamento por tu, frases curtas.";
const LEARNED = "Estilo aprendido novo.";
const SENT = "https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages";
type Cb = (r: { status: string; value?: any }) => void;
let store: Record<string, any>;
let saveOk = true;
let roaming: any;
let fetchMock: ReturnType<typeof vi.fn>;

const json = (status: number, body: unknown) => ({ ok: status < 300, status, json: async () => body });
const REPLY = { ok: true, action: "reply", reply: "Bom dia Ana" };
const route = () =>
  fetchMock.mockImplementation(async (url: string, init: any) => {
    if (url === ANALYZE_URL) {
      const b = JSON.parse(init.body);
      return json(200, b.action === "style" ? { ok: true, action: "style", style: LEARNED } : REPLY);
    }
    if (url.startsWith(SENT))
      return json(200, {
        value: [1, 2, 3].map((i) => ({ id: `m${i}`, subject: `RE: x${i}`, isDraft: false })),
      });
    return json(200, {
      uniqueBody: { contentType: "text", content: "Bom dia, segue o ponto de situação, obrigado." },
    });
  });

const setOffice = () => {
  roaming = {
    get: (k: string) => store[k],
    set: (k: string, v: unknown) => {
      store[k] = JSON.parse(JSON.stringify(v));
    },
    saveAsync: (cb: Cb) => cb({ status: saveOk ? "succeeded" : "failed" }),
  };
  (globalThis as any).Office = {
    CoercionType: { Text: "text" },
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    EventType: { ItemChanged: "itemChanged" },
    context: {
      requirements: { isSetSupported: vi.fn(() => true) },
      roamingSettings: roaming,
      mailbox: {
        item: {
          subject: "Assunto",
          from: { displayName: "Ana", emailAddress: "ana@exemplo.pt" },
          dateTimeCreated: new Date(2026, 0, 2),
          body: { getAsync: (_t: string, cb: Cb) => cb({ status: "succeeded", value: "corpo" }) },
          displayReplyFormAsync: vi.fn(),
          displayReplyForm: vi.fn(),
        },
        addHandlerAsync: vi.fn(),
        removeHandlerAsync: vi.fn(),
      },
    },
  };
};
const click = async (name: string) => {
  await act(async () => {
    fireEvent.click(screen.getByRole("button", { name }));
  });
};
const tab = (name: string) => fireEvent.click(screen.getByRole("tab", { name }));
const analyzeBodies = () =>
  fetchMock.mock.calls.filter((c) => c[0] === ANALYZE_URL).map((c) => JSON.parse(c[1].body));
const graphUsed = () => fetchMock.mock.calls.some((c) => c[0] !== ANALYZE_URL);
const flush = () => act(async () => void (await new Promise((r) => setTimeout(r, 20))));

beforeEach(() => {
  flags.on = true;
  saveOk = true;
  store = {};
  resetStyleSession();
  fetchMock = vi.fn();
  vi.stubGlobal("fetch", fetchMock);
  route();
  (getTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "TOK" });
  (getGraphTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "GTOK" });
  (requestGraphConsent as any).mockReset();
  setOffice();
});
afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  delete (globalThis as any).Office;
});

const withStyle = (o: object = {}) => {
  store.replyStyle = {
    text: STYLE,
    on: true,
    edited: false,
    notified: true,
    learnedAt: "2026-12-01T10:00:00Z",
    ...o,
  };
};

describe("F-016/AC-17 card limits and reload (QA)", () => {
  it("Guardar stays blocked for a text over 1,000 characters (the textarea maxLength is bypassed by a change event)", () => {
    withStyle();
    render(<App />);
    tab("Resposta");
    const ta = screen.getByLabelText(strings.styleTextLabel);
    fireEvent.change(ta, { target: { value: "x".repeat(1001) } });
    const save = screen.getByRole("button", { name: strings.styleSave }) as HTMLButtonElement;
    expect(save.disabled).toBe(true);
    expect(screen.getByText(strings.styleInvalid)).toBeTruthy();
  });
  it("an edited style is shown and used after a simulated pane reload, and never refreshed", async () => {
    withStyle({ text: "o meu texto editado", edited: true, learnedAt: "2020-01-01T00:00:00Z" });
    const first = render(<App />);
    first.unmount();
    resetStyleSession(); // reload
    render(<App />);
    tab("Resposta");
    expect((screen.getByLabelText(strings.styleTextLabel) as HTMLTextAreaElement).value).toBe(
      "o meu texto editado"
    );
    await click("Sugerir resposta");
    await flush();
    expect(analyzeBodies()[0]).toMatchObject({ action: "reply", style: "o meu texto editado" });
    expect(graphUsed()).toBe(false);
  });
  it("Apagar, then a simulated reload: nothing is learned; switch on, then the next reply click may learn", async () => {
    withStyle({ on: false, text: undefined, edited: false });
    store.replyStyle = { on: false, edited: false, notified: true };
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await flush();
    expect(graphUsed()).toBe(false);
    expect(analyzeBodies()[0]).not.toHaveProperty("style");
    cleanup();
    resetStyleSession(); // reload while still off
    render(<App />);
    tab("Resposta");
    await act(
      async () => void fireEvent.click(screen.getByRole("switch", { name: strings.styleToggle }))
    );
    expect(store.replyStyle.on).toBe(true);
    await click("Sugerir resposta");
    await waitFor(() => expect(graphUsed()).toBe(true));
  });
  it("a 1,000-character stored style is sent unchanged", async () => {
    const t = "a".repeat(1000);
    withStyle({ text: t });
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    expect(analyzeBodies()[0].style).toBe(t);
  });
});

describe("F-016/AC-16 one-time line (QA)", () => {
  // Defect candidate D-3 (see report): the one-time line stays in the status region for the whole pane session and
  // comes back after the status message is cleared (typing in the textarea), so it is shown more than once.
  it("D-3: the first-learned line is not shown again after the user edits the text", async () => {
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await waitFor(() => expect(screen.getByText(strings.styleFirstLearned)).toBeTruthy());
    fireEvent.change(screen.getByLabelText(strings.styleTextLabel), { target: { value: "Editado" } });
    await flush();
    expect(screen.queryByText(strings.styleFirstLearned)).toBeNull();
  });
  it("a failed learned save shows no card and no one-time line", async () => {
    saveOk = false;
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await flush();
    expect(screen.queryByText(strings.styleFirstLearned)).toBeNull();
    expect(screen.queryByLabelText(strings.styleTextLabel)).toBeNull();
    expect(store.replyStyle?.text).toBeUndefined();
  });
});

describe("F-016/AC-19 unavailable settings (QA)", () => {
  it("roamingSettings missing: the reply works, no card, no crash, no learning", async () => {
    (globalThis as any).Office.context.roamingSettings = undefined;
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    expect(screen.getByText("Bom dia Ana")).toBeTruthy();
    expect(screen.queryByText(strings.styleTitle)).toBeNull();
    expect(analyzeBodies()[0]).not.toHaveProperty("style");
  });
  it("roamingSettings.get throws: the reply still works and carries no style", async () => {
    (globalThis as any).Office.context.roamingSettings.get = () => {
      throw new Error("unavailable");
    };
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    expect(screen.getByText("Bom dia Ana")).toBeTruthy();
    expect(analyzeBodies()[0]).not.toHaveProperty("style");
  });
});

describe("F-016/AC-9 no popup from the learning path (QA)", () => {
  it("a learning run with needConsent never calls the popup or consent helpers", async () => {
    (getGraphTokenSilent as any).mockResolvedValue({ kind: "needConsent" });
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await flush();
    expect(requestGraphConsent).not.toHaveBeenCalled();
    expect(screen.getByText("Bom dia Ana")).toBeTruthy();
    expect(screen.queryByRole("alert")).toBeNull();
  });
});
