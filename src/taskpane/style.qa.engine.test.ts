/* global globalThis, console */
// QA (F-016) added by the qa-tester: gap tests for the learning engine, mocked Office.js, Graph and analyze.
// A test marked it.fails documents a defect found in the product code; it turns red when the defect is fixed (then drop .fails).
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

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
vi.mock("./auth", () => ({ getTokenSilent: vi.fn(), getApp: vi.fn() }));
vi.mock("./graph", async (orig) => ({
  ...(await orig<any>()),
  getGraphTokenSilent: vi.fn(),
  requestGraphConsent: vi.fn(),
}));
import { getTokenSilent } from "./auth";
import { getGraphTokenSilent, requestGraphConsent } from "./graph";
import { ANALYZE_URL } from "./config";
import { isValidStyleText, readStyle } from "./prefs";
import { collectSamples } from "./sentGraph";
import { learnStyle } from "./styleClient";
import { maybeLearn, resetStyleSession } from "./styleLearner";

const NOW = new Date("2026-12-21T10:00:00Z");
const DAY = 86400000;
const ago = (d: number) => new Date(NOW.getTime() - d * DAY).toISOString();
const SENT = "https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages";
const LONG = (i: number) => `Bom dia, segue o ponto de situação número ${i} do projeto, obrigado.`;
const STYLE_TEXT = "Tratamento por tu, frases curtas, agradece no fim.";

let store: Record<string, any>;
let fetchMock: ReturnType<typeof vi.fn>;
let calls: { url: string; init: any }[];
let consoleSpy: ReturnType<typeof vi.spyOn>[];

const json = (status: number, body: unknown) => ({
  ok: status < 300,
  status,
  json: async () => body,
});
const mk = (n: number) =>
  Array.from({ length: n }, (_, i) => ({
    id: `id${i}`,
    subject: `RE: assunto ${i}`,
    sentDateTime: ago(i + 1),
    isDraft: false,
  }));
const okBody = { uniqueBody: { contentType: "text", content: LONG(1) } };
const analyzeCalls = () => calls.filter((c) => c.url === ANALYZE_URL);
const graphCalls = () => calls.filter((c) => c.url.startsWith("https://graph.microsoft.com"));

// Routes: list (n messages), body per id, analyze answer.
const net = (o: { list?: number; body?: (id: string) => any; analyze?: () => any } = {}) => {
  fetchMock.mockImplementation(async (url: string, init: any) => {
    calls.push({ url, init });
    if (url.startsWith(SENT)) return json(200, { value: mk(o.list ?? 5) });
    if (url.includes("/me/messages/")) {
      const id = decodeURIComponent(/messages\/([^?]+)\?/.exec(url)![1]);
      return json(200, o.body ? o.body(id) : okBody);
    }
    if (url === ANALYZE_URL)
      return o.analyze ? o.analyze() : json(200, { ok: true, action: "style", style: STYLE_TEXT });
    return json(404, {});
  });
};

beforeEach(() => {
  flags.on = true;
  store = {};
  calls = [];
  resetStyleSession();
  (globalThis as any).Office = {
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    context: {
      roamingSettings: {
        get: (k: string) => store[k],
        set: (k: string, v: unknown) => {
          store[k] = JSON.parse(JSON.stringify(v));
        },
        saveAsync: (cb: (r: { status: string }) => void) => cb({ status: "succeeded" }),
      },
    },
  };
  fetchMock = vi.fn();
  vi.stubGlobal("fetch", fetchMock);
  (getGraphTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "GTOK" });
  (requestGraphConsent as any).mockReset();
  (getTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "BTOK" });
  consoleSpy = (["log", "warn", "error", "info", "debug"] as const).map((k) =>
    vi.spyOn(console, k).mockImplementation(() => {})
  );
  net();
});
afterEach(() => {
  consoleSpy.forEach((s) => s.mockRestore());
  vi.useRealTimers();
  vi.unstubAllGlobals();
  delete (globalThis as any).Office;
});

describe("F-016/AC-12 sample floor and empty states (QA)", () => {
  it("two usable samples: nothing is sent to the backend and nothing is saved as a style", async () => {
    net({ list: 2 });
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(0);
    expect(store.replyStyle?.text).toBeUndefined();
    expect(store.replyStyle?.lastTry).toBe(NOW.toISOString());
  });
  it("three usable samples: the call is made (3 to 9 proceeds)", async () => {
    net({ list: 3 });
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(1);
    expect(JSON.parse(analyzeCalls()[0].init.body).body.split("\n---\n")).toHaveLength(3);
  });
  it("every body HTML or too short: zero samples, no backend call, silent", async () => {
    net({
      list: 4,
      body: (id) =>
        id === "id0"
          ? { uniqueBody: { contentType: "html", content: "<p>" + "a".repeat(80) + "</p>" } }
          : { uniqueBody: { contentType: "text", content: "Ok, obrigado." } },
    });
    expect(await collectSamples("GTOK", undefined, NOW)).toEqual([]);
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(0);
    for (const s of consoleSpy) expect(s).not.toHaveBeenCalled();
  });
  it("an empty mailbox (no sent replies): ends silently with no backend call", async () => {
    net({ list: 0 });
    await expect(maybeLearn(NOW)).resolves.toBeUndefined();
    expect(analyzeCalls()).toHaveLength(0);
  });
  it("a next link with plain http or another host is never followed", async () => {
    fetchMock.mockImplementation(async (url: string, init: any) => {
      calls.push({ url, init });
      if (url.startsWith(SENT))
        return json(200, {
          value: mk(1),
          "@odata.nextLink": "http://graph.microsoft.com/v1.0/next",
        });
      return json(200, okBody);
    });
    await collectSamples("GTOK", undefined, NOW);
    expect(calls.some((c) => c.url.includes("/next"))).toBe(false);
  });
});

describe("F-016/AC-10, AC-12, AC-13 timeouts (QA, fake timers)", () => {
  it("the listing GET gives up after 10 s and the run ends with null", async () => {
    vi.useFakeTimers();
    fetchMock.mockImplementation(
      (_u: string, init: any) =>
        new Promise((_res, rej) =>
          init.signal.addEventListener("abort", () =>
            rej(Object.assign(new Error("a"), { name: "AbortError" }))
          )
        )
    );
    const p = collectSamples("GTOK", undefined, NOW);
    await vi.advanceTimersByTimeAsync(10001);
    expect(await p).toBeNull();
  });
  it("the analyze POST gives up after 40 s and resolves null", async () => {
    vi.useFakeTimers();
    fetchMock.mockImplementation(
      (_u: string, init: any) =>
        new Promise((_res, rej) =>
          init.signal.addEventListener("abort", () =>
            rej(Object.assign(new Error("a"), { name: "AbortError" }))
          )
        )
    );
    const p = learnStyle("BTOK", ["a", "b", "c"]);
    await vi.advanceTimersByTimeAsync(40001);
    expect(await p).toBeNull();
  });
});

describe("F-016/AC-13, AC-15 text bounds (QA)", () => {
  it("a 1,000-character style is accepted, 1,001 is rejected (server limit)", async () => {
    net({ analyze: () => json(200, { ok: true, action: "style", style: "a".repeat(1000) }) });
    expect(await learnStyle("BTOK", ["a", "b", "c"])).toBe("a".repeat(1000));
    net({ analyze: () => json(200, { ok: true, action: "style", style: "a".repeat(1001) }) });
    expect(await learnStyle("BTOK", ["a", "b", "c"])).toBeNull();
  });
  it("samples joined with ---: 10 samples of 1,000 characters stay under the 12,000 server limit", async () => {
    const big = "x".repeat(1000);
    const body = [big, big, big, big, big, big, big, big, big, big].join("\n---\n");
    expect(body.length).toBeLessThanOrEqual(12000);
    await learnStyle("BTOK", Array(10).fill(big));
    expect(JSON.parse(analyzeCalls()[0].init.body).body.length).toBeLessThanOrEqual(12000);
  });
});

describe("F-016/AC-14, AC-15 30-day and retry clock (QA)", () => {
  const learned = (o: object) => ({
    text: STYLE_TEXT,
    on: true,
    edited: false,
    notified: true,
    learnedAt: ago(0),
    ...o,
  });
  it("an edited style is never overwritten across a 31-day clock", async () => {
    store.replyStyle = learned({ text: "o meu texto editado", edited: true, learnedAt: ago(0) });
    await maybeLearn(NOW);
    await maybeLearn(new Date(NOW.getTime() + 31 * DAY));
    await maybeLearn(new Date(NOW.getTime() + 400 * DAY));
    expect(analyzeCalls()).toHaveLength(0);
    expect(store.replyStyle.text).toBe("o meu texto editado");
    expect(store.replyStyle.edited).toBe(true);
  });
  it("a non-edited style is refreshed after 31 days, not after 29", async () => {
    store.replyStyle = learned({ learnedAt: ago(29) });
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(0);
    await maybeLearn(new Date(NOW.getTime() + 2 * DAY)); // 31 days after the learn
    expect(analyzeCalls()).toHaveLength(1);
    expect(store.replyStyle.learnedAt).toBe(new Date(NOW.getTime() + 2 * DAY).toISOString());
  });
  it("a failed try is retried after 24 h and not after 23 h 50 min", async () => {
    net({ list: 1 }); // under 3 samples: a failure
    await maybeLearn(NOW);
    const first = calls.length;
    resetStyleSession();
    await maybeLearn(new Date(NOW.getTime() + 23 * 3600000 + 50 * 60000));
    expect(calls.length).toBe(first);
    resetStyleSession();
    await maybeLearn(new Date(NOW.getTime() + 24 * 3600000 + 60000));
    expect(calls.length).toBeGreaterThan(first);
  });
  it("a future learnedAt or lastTry counts as old (clock skew cannot block a refresh forever)", async () => {
    store.replyStyle = learned({ learnedAt: ago(-5) });
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(1); // a future learnedAt is treated as old, so it refreshes
  });
});

describe("F-016/AC-17 Apagar and relearn across a reload (QA)", () => {
  it("after Apagar nothing is learned, also after a simulated reload; switch on then learns again", async () => {
    store.replyStyle = { on: false, edited: false, notified: true };
    resetStyleSession(); // simulated pane reload
    await maybeLearn(NOW);
    expect(calls).toHaveLength(0);
    // what the card's switch writes when turned on (lastTry dropped), then the next reply click
    store.replyStyle = { on: true, edited: false, notified: true };
    resetStyleSession();
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(1);
    expect(store.replyStyle.text).toBe(STYLE_TEXT);
  });
});

describe("F-016/AC-9, AC-15 silent failures (QA)", () => {
  it("roamingSettings missing: no exception and nothing is shown", async () => {
    delete (globalThis as any).Office.context.roamingSettings;
    await expect(maybeLearn(NOW)).resolves.toBeUndefined();
    for (const s of consoleSpy) expect(s).not.toHaveBeenCalled();
    expect(requestGraphConsent).not.toHaveBeenCalled();
  });
  // Defect candidate D-2 (see report): the lastTry write result is ignored (styleLearner.ts:54), so when settings cannot
  // be written the run still reads the Sent Items and sends samples to OpenAI, and the 24 h retry guard is never stored.
  it("D-2: no mail is read and nothing is sent to OpenAI when lastTry cannot be saved", async () => {
    (globalThis as any).Office.context.roamingSettings.saveAsync = (cb: any) =>
      cb({ status: "failed" });
    await maybeLearn(NOW);
    expect(graphCalls()).toHaveLength(0);
    expect(analyzeCalls()).toHaveLength(0);
  });
  it("a Graph 401 (no access) ends silently, lastTry only", async () => {
    fetchMock.mockImplementation(async (url: string, init: any) => {
      calls.push({ url, init });
      return json(401, {});
    });
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(0);
    expect(store.replyStyle.text).toBeUndefined();
    expect(store.replyStyle.lastTry).toBe(NOW.toISOString());
  });
});

describe("F-016/AC-17 text validity in storage (QA)", () => {
  it("isValidStyleText rejects blank, markup and over-long text", () => {
    expect(isValidStyleText("")).toBe(false);
    expect(isValidStyleText("   ")).toBe(false);
    expect(isValidStyleText("a<b")).toBe(false);
    expect(isValidStyleText("a".repeat(1001))).toBe(false);
    expect(isValidStyleText("a".repeat(1000))).toBe(true);
  });
  // Regression for former defect D-1 (fixed in prefs.ts by normalising like the server): invisible-only text is not a style.
  it("a text of only invisible or control characters is not a valid style", () => {
    expect(isValidStyleText("\u200B")).toBe(false);
    expect(isValidStyleText("\u0007")).toBe(false);
  });
  it("readStyle drops a stored text that is only markup, and a stored invalid on value means on", () => {
    store.replyStyle = { text: "<b>x</b>", on: "no" };
    expect(readStyle().text).toBeUndefined();
    expect(readStyle().on).toBe(true);
  });
});
