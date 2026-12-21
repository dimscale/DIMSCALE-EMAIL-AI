/* global globalThis, URL, AbortSignal, AbortController, setTimeout, console */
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
import { readActiveStyle, readStyle, saveStyle } from "./prefs";
import { collectSamples, isReplyCandidate } from "./sentGraph";
import { learnStyle } from "./styleClient";
import { maybeLearn, resetStyleSession } from "./styleLearner";

const NOW = new Date("2026-12-21T10:00:00Z");
const DAY = 86400000;
const ago = (d: number) => new Date(NOW.getTime() - d * DAY).toISOString();
const SENT = "https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages";
const LONG = (i: number) => `Bom dia, segue o ponto de situação número ${i} do projeto, obrigado.`;
const STYLE_TEXT = "Tratamento por tu, frases curtas, agradece no fim.";

let store: Record<string, any>;
let saveOk: boolean;
let saves: any[];
let fetchMock: ReturnType<typeof vi.fn>;
let calls: { url: string; init: any }[];
let consoleSpy: ReturnType<typeof vi.spyOn>[];

const json = (status: number, body: unknown) => ({
  ok: status < 300,
  status,
  json: async () => body,
});
const mk = (n: number, o: (i: number) => object = () => ({})) =>
  Array.from({ length: n }, (_, i) => ({
    id: `id${i}`,
    subject: `RE: assunto ${i}`,
    sentDateTime: ago(i + 1),
    isDraft: false,
    ...o(i),
  }));
type Net = { list?: any[]; pages?: any[][]; body?: (id: string) => any; analyze?: () => any };
const okBody = { uniqueBody: { contentType: "text", content: LONG(1) } };
const net = (n: Net = {}) => {
  fetchMock.mockImplementation(async (url: string, init: any) => {
    calls.push({ url, init });
    if (url.startsWith(SENT) || url.includes("/page")) {
      const page = url.includes("/page") ? Number(/page(\d)/.exec(url)![1]) - 1 : 0;
      const pages = n.pages ?? [n.list ?? mk(5)];
      return json(200, {
        value: pages[page] ?? [],
        ...(pages[page + 1]
          ? { "@odata.nextLink": `https://graph.microsoft.com/v1.0/page${page + 2}?x=1` }
          : {}),
      });
    }
    const m = /\/me\/messages\/([^?]+)\?/.exec(url);
    if (m) return json(200, n.body ? n.body(decodeURIComponent(m[1])) : okBody);
    if (url === ANALYZE_URL)
      return n.analyze ? n.analyze() : json(200, { ok: true, action: "style", style: STYLE_TEXT });
    return json(404, {});
  });
};
const graphCalls = () => calls.filter((c) => c.url.startsWith("https://graph.microsoft.com"));
const readCalls = () => calls.filter((c) => c.url.includes("/me/messages/"));
const analyzeCalls = () => calls.filter((c) => c.url === ANALYZE_URL);

beforeEach(() => {
  flags.on = true;
  store = {};
  saveOk = true;
  saves = [];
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
        remove: (k: string) => {
          delete store[k];
        },
        saveAsync: (cb: (r: { status: string }) => void) => {
          saves.push(JSON.parse(JSON.stringify(store.replyStyle ?? null)));
          cb({ status: saveOk ? "succeeded" : "failed" });
        },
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
  vi.unstubAllGlobals();
  delete (globalThis as any).Office;
});

describe("collectSamples (F-016/AC-10, AC-11, AC-12)", () => {
  it("sends GETs with the exact query, at most 3 pages, only graph.microsoft.com", async () => {
    net({ pages: [mk(1), mk(1), mk(1), mk(1)] });
    await collectSamples("T", new AbortController().signal, NOW);
    const lists = graphCalls().filter((c) => !c.url.includes("/me/messages/"));
    expect(lists).toHaveLength(3);
    const u = new URL(lists[0].url);
    expect(u.origin + u.pathname).toBe(SENT);
    expect(u.searchParams.get("$select")).toBe("id,subject,sentDateTime,isDraft");
    expect(u.searchParams.get("$filter")).toBe(`sentDateTime ge ${ago(180)}`);
    expect(u.searchParams.get("$orderby")).toBe("sentDateTime desc");
    expect(u.searchParams.get("$top")).toBe("50");
    for (const c of graphCalls()) {
      expect(c.init.method).toBe("GET");
      expect(c.init.signal).toBeInstanceOf(AbortSignal);
      expect(c.init.headers.Authorization).toBe("Bearer T");
    }
  });
  it("ignores a next link to another host", async () => {
    fetchMock.mockImplementation(async (url: string, init: any) => {
      calls.push({ url, init });
      return url.startsWith(SENT)
        ? json(200, { value: mk(1), "@odata.nextLink": "https://evil.example/x" })
        : json(200, okBody);
    });
    await collectSamples("T", undefined, NOW);
    expect(calls.some((c) => c.url.includes("evil"))).toBe(false);
  });
  it("accepts only replies and forwards, not drafts or automatic replies", () => {
    const yes = ["RE: a", "  re : a", "Res: a", "ENC: a", "FW: a", "Fwd: a"];
    const no = [
      "Proposta",
      "Resposta automática: x",
      "Automatic reply: x",
      "RE: Automatic reply: x",
    ];
    for (const s of yes) expect(isReplyCandidate({ id: "1", subject: s }), s).toBe(true);
    for (const s of no) expect(isReplyCandidate({ id: "1", subject: s }), s).toBe(false);
    expect(isReplyCandidate({ id: "1", subject: "RE: a", isDraft: true })).toBe(false);
    expect(isReplyCandidate({ subject: "RE: a" })).toBe(false);
  });
  it("reads at most 30 messages, 2 in flight, and stops at 10 samples", async () => {
    let inflight = 0;
    let peak = 0;
    fetchMock.mockImplementation(async (url: string, init: any) => {
      calls.push({ url, init });
      if (url.startsWith(SENT)) return json(200, { value: mk(50) });
      inflight++;
      peak = Math.max(peak, inflight);
      await new Promise((r) => setTimeout(r, 1));
      inflight--;
      return json(200, { uniqueBody: { contentType: "text", content: "x" } });
    });
    expect(await collectSamples("T", undefined, NOW)).toEqual([]);
    expect(readCalls()).toHaveLength(30);
    expect(peak).toBeLessThanOrEqual(2);
    calls = [];
    net({ list: mk(50) });
    expect(await collectSamples("T", undefined, NOW)).toHaveLength(10);
    expect(readCalls().length).toBeLessThanOrEqual(11);
  });
  it("reads uniqueBody as text, skips html and short bodies, cuts to 1,000 characters", async () => {
    net({
      list: mk(4),
      body: (id) =>
        id === "id0"
          ? { uniqueBody: { contentType: "html", content: "<p>" + "a".repeat(60) + "</p>" } }
          : id === "id1"
            ? { uniqueBody: { contentType: "text", content: "curto" } }
            : id === "id2"
              ? { uniqueBody: { contentType: "text", content: "  " + "😀".repeat(900) + "  " } }
              : { uniqueBody: { contentType: "TEXT", content: LONG(3) } },
    });
    const s = (await collectSamples("T", undefined, NOW))!;
    expect(s).toHaveLength(2);
    expect(s[0].length).toBeLessThanOrEqual(1000);
    expect(s[0]).not.toMatch(/[\uD800-\uDBFF]$/);
    const read = readCalls()[0];
    expect(new URL(read.url).searchParams.get("$select")).toBe("uniqueBody");
    expect(read.init.headers.Prefer).toBe('outlook.body-content-type="text"');
  });
  it("returns null on a Graph failure", async () => {
    fetchMock.mockResolvedValue(json(500, {}));
    expect(await collectSamples("T", undefined, NOW)).toBeNull();
  });
});

describe("learnStyle (F-016/AC-13)", () => {
  it("posts exactly the five keys with the two headers", async () => {
    expect(await learnStyle("BTOK", ["a", "b"])).toBe(STYLE_TEXT);
    const [c] = analyzeCalls();
    expect(c.init.method).toBe("POST");
    expect(c.init.headers).toEqual({
      Authorization: "Bearer BTOK",
      "Content-Type": "application/json",
    });
    expect(JSON.parse(c.init.body)).toEqual({
      action: "style",
      subject: "",
      fromName: "",
      fromDomain: "",
      body: "a\n---\nb",
    });
  });
  it("resolves null for a bad status, an invalid text or an abort", async () => {
    for (const r of [
      json(422, {}),
      json(200, { ok: true, action: "style", style: "tem <b>html</b>" }),
      json(200, { ok: true, action: "style", style: "x".repeat(1001) }),
      json(200, { ok: true, action: "reply", style: "x" }),
    ]) {
      fetchMock.mockResolvedValueOnce(r);
      expect(await learnStyle("T", ["a"])).toBeNull();
    }
    const c = new AbortController();
    c.abort();
    expect(await learnStyle("T", ["a"], c.signal)).toBeNull();
  });
});

describe("maybeLearn (F-016/AC-9, AC-14, AC-15, AC-16)", () => {
  it("sends nothing from the mail but the sample text, and never the Graph token to the backend", async () => {
    net({
      list: mk(4, (i) => ({
        subject: `RE: Contrato ana${i}@cliente.pt`,
        from: { emailAddress: { address: "ana@cliente.pt", name: "Ana Silva" } },
        toRecipients: [{ emailAddress: { address: "rui@x.pt" } }],
      })),
    });
    await maybeLearn(NOW);
    const [c] = analyzeCalls();
    expect(Object.keys(JSON.parse(c.init.body))).toEqual([
      "action",
      "subject",
      "fromName",
      "fromDomain",
      "body",
    ]);
    expect(c.init.body).not.toMatch(/cliente\.pt|Ana Silva|rui@|Contrato|id0|sentDateTime|2026-/);
    expect(JSON.stringify(c.init)).not.toContain("GTOK");
    expect(getGraphTokenSilent).toHaveBeenCalledWith(["https://graph.microsoft.com/Mail.Read"]);
    expect(requestGraphConsent).not.toHaveBeenCalled();
    expect(store.replyStyle.text).toBe(STYLE_TEXT);
  });
  it("saves the learned style with learnedAt, edited false, no review", async () => {
    await maybeLearn(NOW);
    expect(store.replyStyle).toMatchObject({
      text: STYLE_TEXT,
      on: true,
      learnedAt: NOW.toISOString(),
      edited: false,
      notified: false, // only a card that shows the line stores true
      lastTry: NOW.toISOString(),
    });
    expect(saves).toHaveLength(2); // lastTry at the start, the learned style at the end
    expect(saves[0].text).toBeUndefined();
  });

  const learned = (o: object) => ({
    text: STYLE_TEXT,
    on: true,
    edited: false,
    notified: true,
    learnedAt: ago(40),
    ...o,
  });
  it.each([
    ["no style, never tried", undefined, true],
    ["no style, tried 2 h ago", { on: true, lastTry: ago(2 / 24) }, false],
    ["no style, tried 25 h ago", { on: true, lastTry: ago(25 / 24) }, true],
    ["switched off", { on: false }, false],
    ["learned 10 days ago", learned({ learnedAt: ago(10) }), false],
    ["learned 40 days ago", learned({}), true],
    ["learned 40 days ago, tried 2 h ago", learned({ lastTry: ago(2 / 24) }), false],
    ["learned 400 days ago but edited", learned({ edited: true, learnedAt: ago(400) }), false],
    ["wrong type in storage", "garbage", true],
  ])("trigger: %s", async (_n, stored, runs) => {
    if (stored !== undefined) store.replyStyle = stored;
    await maybeLearn(NOW);
    expect(analyzeCalls().length > 0).toBe(runs);
    expect(graphCalls().length > 0).toBe(runs);
  });
  it("never starts with the flag off, and only once per pane session", async () => {
    flags.on = false;
    await maybeLearn(NOW);
    expect(calls).toHaveLength(0);
    expect(saves).toHaveLength(0);
    flags.on = true;
    store.replyStyle = { on: true, lastTry: ago(3) };
    await maybeLearn(NOW);
    const n = calls.length;
    expect(n).toBeGreaterThan(0);
    store.replyStyle = { on: true, lastTry: ago(3) };
    await maybeLearn(NOW);
    expect(calls).toHaveLength(n);
  });
  it("saves only lastTry on every failure, silently, with no popup", async () => {
    const failures: [string, () => void][] = [
      [
        "needConsent",
        () => (getGraphTokenSilent as any).mockResolvedValue({ kind: "needConsent" }),
      ],
      [
        "denied",
        () => (getGraphTokenSilent as any).mockResolvedValue({ kind: "denied", code: "x" }),
      ],
      ["graph 500", () => fetchMock.mockResolvedValue(json(500, {}))],
      ["under 3 samples", () => net({ list: mk(2) })],
      ["analyze 429", () => net({ analyze: () => json(429, { error: "cap_reached" }) })],
      [
        "invalid text",
        () => net({ analyze: () => json(200, { ok: true, action: "style", style: "<b>x</b>" }) }),
      ],
      [
        "no backend token",
        () => (getTokenSilent as any).mockResolvedValue({ kind: "needConsent" }),
      ],
      [
        "analyze network",
        () =>
          fetchMock.mockImplementation(async (u: string) => {
            if (u === ANALYZE_URL) throw new Error("boom");
            return u.startsWith(SENT) ? json(200, { value: mk(5) }) : json(200, okBody);
          }),
      ],
    ];
    for (const [name, arrange] of failures) {
      store = {};
      saves = [];
      calls = [];
      resetStyleSession();
      net();
      arrange();
      await expect(maybeLearn(NOW), name).resolves.toBeUndefined();
      expect(store.replyStyle?.text, name).toBeUndefined();
      expect(store.replyStyle?.lastTry, name).toBe(NOW.toISOString());
      expect(requestGraphConsent, name).not.toHaveBeenCalled();
    }
    for (const s of consoleSpy) expect(s).not.toHaveBeenCalled();
  });
  it.each([
    ["deleted", () => (store.replyStyle = { on: false, edited: false, notified: false })],
    ["switched off", () => (store.replyStyle = { ...store.replyStyle, on: false })],
    ["edited", () => (store.replyStyle = { ...store.replyStyle, text: "meu texto", edited: true })],
  ])("discards the result when the user %s while the run was going", async (_n, change) => {
    store.replyStyle = learned({ text: "antigo" });
    net({
      analyze: () => {
        change();
        return json(200, { ok: true, action: "style", style: STYLE_TEXT });
      },
    });
    await maybeLearn(NOW);
    expect(analyzeCalls()).toHaveLength(1);
    expect(store.replyStyle.text).not.toBe(STYLE_TEXT);
  });
  it("Apagar stops relearning until the switch is turned on", async () => {
    store.replyStyle = { on: false, edited: false, notified: true };
    await maybeLearn(NOW);
    expect(calls).toHaveLength(0);
  });
});

describe("prefs: storage of replyStyle (F-016/AC-18, AC-19)", () => {
  it("reads tolerantly: wrong types mean no style", () => {
    for (const v of [
      null,
      5,
      "x",
      [],
      { text: 5 },
      { text: "   " },
      { text: "a<b" },
      { text: "x".repeat(1001) },
    ]) {
      store.replyStyle = v;
      expect(readStyle().text, JSON.stringify(v)).toBeUndefined();
    }
    store.replyStyle = { text: 5, on: "no", learnedAt: "junk" };
    expect(readStyle()).toEqual({ on: true, edited: false, notified: false });
    (globalThis as any).Office.context.roamingSettings.get = () => {
      throw new Error("x");
    };
    expect(readStyle().text).toBeUndefined();
    delete (globalThis as any).Office.context.roamingSettings;
    expect(readStyle().text).toBeUndefined();
  });
  it("an absent on counts as on; the active text needs the flag, the switch and a valid text", () => {
    store.replyStyle = { text: STYLE_TEXT };
    expect(readActiveStyle()).toBe(STYLE_TEXT);
    store.replyStyle = { text: STYLE_TEXT, on: false };
    expect(readActiveStyle()).toBeUndefined();
    store.replyStyle = { text: STYLE_TEXT };
    flags.on = false;
    expect(readActiveStyle()).toBeUndefined();
  });
  it("saveStyle writes the one key and never rejects", async () => {
    const st = { on: true, edited: false, notified: false };
    expect(await saveStyle(st)).toBe(true);
    expect(Object.keys(store)).toEqual(["replyStyle"]);
    saveOk = false;
    expect(await saveStyle(st)).toBe(false);
    delete (globalThis as any).Office;
    expect(await saveStyle(st)).toBe(false);
  });
});
