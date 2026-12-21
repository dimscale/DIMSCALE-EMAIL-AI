/* global globalThis, setTimeout */
import * as React from "react";
import { readFileSync } from "fs";
import { join } from "path";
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
let order: string[];
let fetchMock: ReturnType<typeof vi.fn>;
let handler: (() => void) | undefined;
let signals: AbortSignal[];

const json = (status: number, body: unknown) => ({
  ok: status < 300,
  status,
  json: async () => body,
});
const REPLY = { ok: true, action: "reply", reply: "Bom dia Ana" };
const SUMMARY = {
  ok: true,
  action: "summarize",
  summary: {
    points: ["a"],
    type: "",
    priority: "",
    tone: "",
    deadline: null,
    requestedAction: null,
  },
};
const route = (graphPending = false) =>
  fetchMock.mockImplementation(async (url: string, init: any) => {
    if (url === ANALYZE_URL) {
      const b = JSON.parse(init.body);
      order.push(`analyze:${b.action}`);
      return json(
        200,
        b.action === "style"
          ? { ok: true, action: "style", style: LEARNED }
          : b.action === "summarize"
            ? SUMMARY
            : b.action === "translate"
              ? { ok: true, action: "translate", translation: { subject: "", body: "t" } }
              : REPLY
      );
    }
    order.push("graph");
    signals.push(init.signal);
    if (graphPending) return new Promise(() => {});
    if (url.startsWith(SENT))
      return json(200, {
        value: [1, 2, 3].map((i) => ({ id: `m${i}`, subject: `RE: x${i}`, isDraft: false })),
      });
    return json(200, {
      uniqueBody: { contentType: "text", content: "Bom dia, segue o ponto de situação, obrigado." },
    });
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
        saveAsync: (cb: Cb) => cb({ status: saveOk ? "succeeded" : "failed" }),
      },
      mailbox: {
        item,
        addHandlerAsync: vi.fn((e: string, h: () => void) => {
          if (e === "itemChanged") handler = h;
        }),
        removeHandlerAsync: vi.fn(),
      },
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
const graphUsed = () => fetchMock.mock.calls.some((c) => c[0] !== ANALYZE_URL);
const flush = () => act(async () => void (await new Promise((r) => setTimeout(r, 20))));

beforeEach(() => {
  flags.on = true;
  saveOk = true;
  store = {};
  order = [];
  signals = [];
  handler = undefined;
  resetStyleSession();
  fetchMock = vi.fn();
  vi.stubGlobal("fetch", fetchMock);
  route();
  (getTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "TOK" });
  (getGraphTokenSilent as any).mockReset().mockImplementation(async () => {
    order.push("graphToken");
    return { kind: "token", token: "GTOK" };
  });
  (requestGraphConsent as any).mockReset();
  setOffice(readItem());
});
afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
});

describe("trigger and order (F-016/AC-14)", () => {
  it("sends nothing before a reply click", async () => {
    render(<App />);
    tab("Resposta");
    await flush();
    expect(fetchMock).not.toHaveBeenCalled();
    expect(getGraphTokenSilent).not.toHaveBeenCalled();
  });
  it("issues the reply fetch before any Graph read; a request without a profile is unchanged", async () => {
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await waitFor(() => expect(order).toContain("graph"));
    expect(order[0]).toBe("analyze:reply");
    expect(order.indexOf("graphToken")).toBeGreaterThan(0);
    expect(Object.keys(analyzeBodies()[0])).toEqual([
      "action",
      "subject",
      "fromName",
      "fromDomain",
      "body",
      "language",
      "tone",
    ]);
    expect(screen.getByText("Bom dia Ana")).toBeTruthy();
  });
  it("a never-resolving Graph read does not block the reply, and no popup is ever used", async () => {
    route(true);
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    expect(screen.getByText("Bom dia Ana")).toBeTruthy();
    await flush();
    expect(requestGraphConsent).not.toHaveBeenCalled();
  });
  it("a failing silent token renders nothing and the reply works", async () => {
    (getGraphTokenSilent as any).mockResolvedValue({ kind: "needConsent" });
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await flush();
    expect(screen.getByText("Bom dia Ana")).toBeTruthy();
    expect(screen.queryByRole("alert")).toBeNull();
    expect(screen.queryByRole("button", { name: /autorizar|aprender|atualizar/i })).toBeNull();
    expect(requestGraphConsent).not.toHaveBeenCalled();
  });
  it("summarize and translate never start learning and never carry style", async () => {
    store.replyStyle = { text: STYLE, on: true, edited: false, notified: true };
    render(<App />);
    await click("Resumir");
    tab("Traduzir");
    await click("Traduzir");
    await flush();
    expect(graphUsed()).toBe(false);
    for (const b of analyzeBodies()) expect(b).not.toHaveProperty("style");
  });
  it("refine also starts the run (once per session) and carries the style", async () => {
    store.replyStyle = {
      text: STYLE,
      on: true,
      edited: false,
      notified: true,
      learnedAt: "2020-01-01T00:00:00Z",
    };
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await flush();
    fireEvent.change(screen.getByLabelText(strings.aiRefineLabel), {
      target: { value: "mais curto" },
    });
    await click(strings.aiRefineSend);
    const bodies = analyzeBodies().filter((b) => b.action === "reply");
    expect(bodies).toHaveLength(2);
    expect(bodies[1]).toMatchObject({ instruction: "mais curto", style: LEARNED }); // the learned text applies from the next request;
    expect(analyzeBodies().filter((b) => b.action === "style")).toHaveLength(1);
  });
  it("the run survives an item change but stops when the pane unmounts", async () => {
    route(true);
    const { unmount } = render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await waitFor(() => expect(signals).toHaveLength(1));
    act(() => handler?.());
    expect(signals[0].aborted).toBe(false);
    unmount();
    expect(signals[0].aborted).toBe(true);
  });
  it("compose: the suggestion carries the style and may start the run", async () => {
    store.replyStyle = {
      text: STYLE,
      on: true,
      edited: false,
      notified: true,
      learnedAt: "2020-01-01T00:00:00Z",
    };
    setOffice(composeItem());
    render(<App />);
    await click("Sugerir resposta");
    await waitFor(() => expect(order).toContain("graph"));
    expect(analyzeBodies()[0]).toMatchObject({ action: "reply", style: STYLE });
    expect(order[0]).toBe("analyze:reply");
  });
  it("auto reply carries the style but never starts the run", async () => {
    store.replyStyle = {
      text: STYLE,
      on: true,
      edited: false,
      notified: true,
      learnedAt: "2020-01-01T00:00:00Z",
    };
    store.autoReply = true;
    store.autoReplyConsent = true;
    render(<App />);
    tab("Resposta");
    await waitFor(() => expect(analyzeBodies()).toHaveLength(1), { timeout: 3000 });
    expect(analyzeBodies()[0]).toMatchObject({ action: "reply", style: STYLE });
    await flush();
    expect(graphUsed()).toBe(false);
  });
});

describe("use in replies (F-016/AC-18)", () => {
  it.each([
    ["on, valid", { text: STYLE, on: true }, STYLE],
    ["on absent", { text: STYLE }, STYLE],
    ["off", { text: STYLE, on: false }, undefined],
    ["deleted", { on: false }, undefined],
    ["blank", { text: "   " }, undefined],
    ["markup", { text: "<b>x</b>" }, undefined],
    ["too long", { text: "x".repeat(1001) }, undefined],
    ["wrong type", "garbage", undefined],
  ])("reply request, style %s", async (_n, stored, want) => {
    store.replyStyle = stored;
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    const b = analyzeBodies()[0];
    if (want) expect(b.style).toBe(want);
    else expect(b).not.toHaveProperty("style");
  });
  it("with the flag off: no card, no Graph, no style", async () => {
    flags.on = false;
    store.replyStyle = { text: STYLE, on: true, learnedAt: "2020-01-01T00:00:00Z" };
    render(<App />);
    tab("Resposta");
    expect(screen.queryByText(strings.styleTitle)).toBeNull();
    await click("Sugerir resposta");
    await flush();
    expect(analyzeBodies()[0]).not.toHaveProperty("style");
    expect(graphUsed()).toBe(false);
  });
});

describe("card O meu estilo (F-016/AC-16, AC-17, AC-20)", () => {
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
  it("is hidden without a style, shows the learned text, date, switch and no learn button", () => {
    render(<App />);
    tab("Resposta");
    expect(screen.queryByText(strings.styleTitle)).toBeNull();
    cleanup();
    withStyle();
    render(<App />);
    tab("Resposta");
    const ta = screen.getByLabelText(strings.styleTextLabel) as HTMLTextAreaElement;
    expect(ta.value).toBe(STYLE);
    expect(ta.maxLength).toBe(1000);
    expect(screen.getByText(strings.styleLearnedOn("01/12/2026"))).toBeTruthy();
    expect(screen.getByRole("switch", { name: strings.styleToggle })).toBeTruthy();
    expect(screen.queryByRole("button", { name: /aprender|atualizar|autorizar/i })).toBeNull();
    expect(screen.getByRole("group", { name: strings.styleTitle })).toBeTruthy();
  });
  it("blocks Guardar for blank, over-long or markup text; a valid edit sets edited", async () => {
    withStyle();
    render(<App />);
    tab("Resposta");
    const ta = screen.getByLabelText(strings.styleTextLabel);
    const save = screen.getByRole("button", { name: strings.styleSave }) as HTMLButtonElement;
    expect(save.disabled).toBe(true);
    for (const v of ["   ", "a<b", "b>c"]) {
      fireEvent.change(ta, { target: { value: v } });
      expect(save.disabled, v).toBe(true);
    }
    expect(screen.getByText(strings.styleInvalid)).toBeTruthy();
    fireEvent.change(ta, { target: { value: "Novo texto" } });
    await click(strings.styleSave);
    expect(store.replyStyle).toMatchObject({ text: "Novo texto", edited: true, on: true });
    expect(screen.getByText(strings.styleSaved)).toBeTruthy();
    expect(screen.getByText(strings.styleSaved).getAttribute("role")).toBe("status");
  });
  it("reports a failed save and keeps the old state", async () => {
    withStyle();
    render(<App />);
    tab("Resposta");
    fireEvent.change(screen.getByLabelText(strings.styleTextLabel), { target: { value: "Novo" } });
    saveOk = false;
    await click(strings.styleSave);
    expect(screen.getByText(strings.styleSaveFailed)).toBeTruthy();
  });
  it("the switch keeps the text and stops use; turning on again allows learning", async () => {
    withStyle();
    render(<App />);
    tab("Resposta");
    await act(
      async () => void fireEvent.click(screen.getByRole("switch", { name: strings.styleToggle }))
    );
    expect(store.replyStyle).toMatchObject({ text: STYLE, on: false });
    await click("Sugerir resposta");
    expect(analyzeBodies()[0]).not.toHaveProperty("style");
    await flush();
    expect(graphUsed()).toBe(false);
  });
  it("Apagar asks for confirmation, removes the text, sets on false and stops learning until the switch is on", async () => {
    withStyle({ learnedAt: "2020-01-01T00:00:00Z" });
    render(<App />);
    tab("Resposta");
    await click(strings.styleDelete);
    expect(screen.getByText(strings.styleConfirmDelete)).toBeTruthy();
    expect(store.replyStyle.text).toBe(STYLE); // not yet
    await act(async () => {
      fireEvent.click(screen.getAllByRole("button", { name: strings.styleCancel })[1]);
    });
    expect(store.replyStyle.text).toBe(STYLE);
    expect(screen.queryByText(strings.styleConfirmDelete)).toBeNull();
    await click(strings.styleDelete);
    await act(async () => {
      fireEvent.click(screen.getByRole("button", { name: strings.styleConfirm }));
    });
    expect(store.replyStyle.text).toBeUndefined();
    expect(store.replyStyle.on).toBe(false);
    expect(screen.getByText(strings.styleDeleted)).toBeTruthy();
    await click("Sugerir resposta");
    await flush();
    expect(graphUsed()).toBe(false);
    expect(analyzeBodies()[0]).not.toHaveProperty("style");
    // switch on again, then a reply click may learn
    await act(
      async () => void fireEvent.click(screen.getByRole("switch", { name: strings.styleToggle }))
    );
    expect(store.replyStyle.on).toBe(true);
    await click("Sugerir resposta");
    await waitFor(() => expect(graphUsed()).toBe(true));
  });
  it("learned for the first time: the card appears with the one-time line", async () => {
    render(<App />);
    tab("Resposta");
    await click("Sugerir resposta");
    await waitFor(() => expect(screen.getByLabelText(strings.styleTextLabel)).toBeTruthy());
    expect((screen.getByLabelText(strings.styleTextLabel) as HTMLTextAreaElement).value).toBe(
      LEARNED
    );
    expect(screen.getByText(strings.styleFirstLearned).getAttribute("role")).toBe("status");
    expect(store.replyStyle.notified).toBe(true);
    expect(store.replyStyle.edited).toBe(false);
  });
});

describe("hygiene and layout (F-016/AC-9, AC-19, AC-20)", () => {
  const files = ["sentGraph.ts", "styleClient.ts", "styleLearner.ts", "StyleCard.tsx"];
  const src = (f: string) => readFileSync(join("src", "taskpane", f), "utf8");
  it("new modules have no console, browser storage, innerHTML, popup, send scope or non-GET Graph", () => {
    for (const f of files) {
      const t = src(f);
      expect(t, f).not.toMatch(/console\./);
      expect(t, f).not.toMatch(/localStorage|sessionStorage|indexedDB|document\.cookie/);
      expect(t, f).not.toMatch(/innerHTML|dangerouslySetInnerHTML/);
      expect(t, f).not.toMatch(/acquireTokenPopup|requestGraphConsent/);
      expect(t, f).not.toMatch(/Mail\.Send|Mail\.ReadWrite|Contacts\.Read/);
    }
    expect(src("sentGraph.ts")).not.toMatch(/method:/);
    expect([...src("styleClient.ts").matchAll(/method:\s*"(\w+)"/g)].map((m) => m[1])).toEqual([
      "POST",
    ]);
    expect(src("styleClient.ts")).not.toMatch(/graph\.microsoft/);
  });
  it("only the key replyStyle is new in prefs", () => {
    expect(src("prefs.ts")).toContain('STYLE_KEY = "replyStyle"');
  });
  it("the card has no fixed width above 280 px", () => {
    for (const m of src("StyleCard.tsx").matchAll(/\b(?:width|minWidth):\s*"(\d+)px"/g))
      expect(Number(m[1])).toBeLessThanOrEqual(280);
  });
});
