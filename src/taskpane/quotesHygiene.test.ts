import { readFileSync } from "fs";
import { join } from "path";
import { describe, expect, it } from "vitest";
import { callWhoami } from "./backend";
import { vi } from "vitest";
import { strings } from "./strings";

// F-014/AC-1, AC-10, AC-33 and the 320 px layout guard for the new modules (static scans).
const mods = [
  "quotesGraph.ts",
  "quotesClient.ts",
  "quotesRows.ts",
  "quotesRun.ts",
  "QuotesTab.tsx",
];
const src = (f: string) => readFileSync(join("src", "taskpane", f), "utf8");

describe("F-014 hygiene", () => {
  it("has no console, browser storage, innerHTML or non-GET Graph method", () => {
    for (const f of mods) {
      const t = src(f);
      expect(t, f).not.toMatch(/console\./);
      expect(t, f).not.toMatch(/localStorage|sessionStorage|indexedDB|document\.cookie/);
      expect(t, f).not.toMatch(/innerHTML|dangerouslySetInnerHTML/);
    }
    const g = src("quotesGraph.ts");
    expect(g).not.toMatch(/method:\s*"(POST|PATCH|PUT|DELETE)"/);
    expect(g).not.toMatch(/\$batch|markAsRead|\/move|\/send|\/reply|\/forward|isRead/);
    expect([...g.matchAll(/method:\s*"(\w+)"/g)].map((m) => m[1])).toEqual(["GET"]);
  });

  it("requests only Mail.Read and never the forbidden scopes", () => {
    const all = [...mods, "graph.ts", "config.ts"].map(src).join("\n");
    expect(all).not.toMatch(/Mail\.Send|Mail\.ReadWrite|Contacts\.Read|Files\.|Sites\./);
    expect(src("graph.ts")).toContain(
      'QUOTES_MAIL_SCOPES = ["https://graph.microsoft.com/Mail.Read"]'
    );
  });

  it("never passes the Graph token to the backend client", () => {
    const c = src("quotesClient.ts");
    expect(c).toMatch(/getTokenSilent/);
    expect(c).not.toMatch(/graphToken|GRAPH_|QUOTES_MAIL_SCOPES/);
  });

  it("keeps the tab layout guard (no nowrap, no fixed width above 280 px) and a short tab label", () => {
    for (const f of ["QuotesTab.tsx"]) {
      expect(src(f)).not.toMatch(/whiteSpace:\s*"(nowrap|pre)"/);
      for (const m of src(f).matchAll(/\b(?:width|minWidth):\s*"(\d+)px"/g))
        expect(Number(m[1])).toBeLessThanOrEqual(280);
    }
    expect(src("QuotesTab.tsx")).toMatch(/overflowX: "auto"/);
    expect(strings.tabQuotes.length).toBeLessThanOrEqual(9);
  });

  it("whoami: quotes is read as a boolean, missing means false", async () => {
    const f = vi.fn();
    vi.stubGlobal("fetch", f);
    f.mockResolvedValueOnce({
      status: 200,
      json: async () => ({ ok: true, name: "A", quotes: true }),
    });
    expect(await callWhoami("t")).toMatchObject({ quotes: true });
    f.mockResolvedValueOnce({ status: 200, json: async () => ({ ok: true, name: "A" }) });
    expect(await callWhoami("t")).toMatchObject({ quotes: false });
    f.mockResolvedValueOnce({
      status: 200,
      json: async () => ({ ok: true, name: "A", quotes: "true" }),
    });
    expect(await callWhoami("t")).toMatchObject({ quotes: false });
    vi.unstubAllGlobals();
  });
});
