/* global process, setTimeout */
// QA (independent) for F-014: gaps in the unit-level coverage. Real quotesGraph and quotesRows code; fetch is mocked.
import { readdirSync, readFileSync, statSync } from "node:fs";
import { join, resolve } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { QUOTES_EXCEL_AVAILABLE, QUOTES_AVAILABLE } from "./config";
import { mapLimit, readEmail, type RunBudget } from "./quotesGraph";
import { buildTsv, formatNumber, textCell, withMessageId } from "./quotesRows";
import type { ExtractedRow } from "./quotesClient";

const json = (body: unknown) => ({ ok: true, status: 200, json: async () => body });

// ---- AC-9: at most 2 emails and 4 Graph requests in flight, all GET --------------------------------
describe("F-014/AC-9 concurrency of the Graph reads (real readEmail, mocked fetch)", () => {
  let inFlight = 0;
  let maxInFlight = 0;
  let methods: string[] = [];
  beforeEach(() => {
    inFlight = 0;
    maxInFlight = 0;
    methods = [];
    vi.stubGlobal(
      "fetch",
      vi.fn(async (url: string, init: { method: string }) => {
        methods.push(init.method);
        inFlight++;
        maxInFlight = Math.max(maxInFlight, inFlight);
        await new Promise((r) => setTimeout(r, 5));
        inFlight--;
        if (url.includes("/attachments/")) return json({ contentBytes: "QUJD" });
        if (url.includes("/attachments"))
          return json({
            value: [
              {
                "@odata.type": "#microsoft.graph.fileAttachment",
                id: "A",
                name: "q.pdf",
                contentType: "application/pdf",
                size: 10,
                isInline: false,
              },
            ],
          });
        return json({ uniqueBody: { contentType: "text", content: "preço 10" } });
      })
    );
  });
  afterEach(() => vi.unstubAllGlobals());

  it("never more than 4 Graph requests at once with 2 emails in flight, every request GET", async () => {
    const budget: RunBudget = { usedBase64: 0 };
    await mapLimit(["m1", "m2", "m3", "m4"], 2, async (id) => {
      await readEmail("T", id, budget);
    });
    expect(maxInFlight).toBeLessThanOrEqual(4);
    expect(maxInFlight).toBeGreaterThan(2); // the reads really overlapped
    expect(methods.length).toBeGreaterThan(0);
    expect(new Set(methods)).toEqual(new Set(["GET"]));
  });
});

// ---- AC-22 / AC-23: decimal comma and formula neutralisation, property style -----------------------
const base: ExtractedRow = {
  receivedDate: "2026-12-10",
  source: "Cotação (2026-12-10)",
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
  vatIncluded: "não",
  deliveryTime: null,
  validity: null,
  conditions: null,
  confidence: "alta",
};
const cellsOf = (rows: ExtractedRow[]) =>
  buildTsv(withMessageId(rows, "<id@x>"))
    .split("\n")
    .slice(1)
    .map((l) => l.split("\t"));

describe("F-014/AC-22 decimal comma (Q-2) and AC-23 formula neutralisation", () => {
  it("1234.5 becomes 1234,5 and 1234567.5 becomes 1234567,5 (no thousands separator, no dot)", () => {
    expect(formatNumber(1234.5)).toBe("1234,5");
    expect(formatNumber(1234567.5)).toBe("1234567,5");
    expect(formatNumber(0.5)).toBe("0,5");
    const [c] = cellsOf([{ ...base, unitPrice: 1234567.5, lineTotal: 1234567.5 }]);
    expect(c[8]).toBe("1234567,5");
    expect(c[9]).toBe("1234567,5");
    expect(c.join("\t")).not.toMatch(/\d\.\d/); // no dot decimal anywhere in the row
  });

  it("a leading double quote is neutralised too (review High 1); a quote inside a cell is left alone", () => {
    expect(textCell('"=1+1')).toBe(`'"=1+1`);
    expect(textCell('"abc')).toBe(`'"abc`);
    expect(textCell('ok "quoted"')).toBe('ok "quoted"');
  });

  it("every text cell of a hostile row is neutralised; numbers stay numbers (checked column by column)", () => {
    const hostile = "=1+1";
    const rows = cellsOf([
      {
        ...base,
        source: "+SUM(A1) (2026-12-10)", // Origem
        coordinator: "@Chefe",
        supplier: hostile,
        supplierContact: "-Ana",
        reference: "\t=2",
        item: "\n+3",
        unit: "=cmd",
        currency: "EUR",
        deliveryTime: "\r-4",
        validity: "@x",
        conditions: "-2+3",
        quantity: -2,
        unitPrice: -0.5,
      },
    ]);
    const [c] = rows;
    expect(c.length).toBe(18);
    expect(c[15]).toBe("'+SUM(A1) (2026-12-10)"); // Origem
    expect(c[1]).toBe("'@Chefe");
    expect(c[2]).toBe(`'${hostile}`);
    expect(c[3]).toBe("'-Ana");
    expect(c[4]).toBe("' =2"); // tab first: replaced by a space and prefixed
    expect(c[5]).toBe("' +3"); // newline first
    expect(c[7]).toBe("'=cmd");
    expect(c[12]).toBe("' -4");
    expect(c[13]).toBe("'@x");
    expect(c[14]).toBe("'-2+3");
    expect(c[6]).toBe("-2"); // negative numbers are numbers, not text
    expect(c[8]).toBe("-0,5");
    // Generic: no cell starts with a formula character unless it is a prefixed text or a plain number.
    for (const cell of c) {
      if (/^[=+\-@]/.test(cell)) expect(cell).toMatch(/^-?\d+(,\d+)?$/);
    }
  });
});

// ---- AC-25 (flag off by default) and AC-33 (hygiene) --------------------------------------------------
const sourceFiles = (dir: string): string[] =>
  readdirSync(dir).flatMap((n) => {
    const p = join(dir, n);
    if (n.includes("-DIM27") || n.includes(".test.")) return []; // conflict copies and tests are not product code
    if (statSync(p).isDirectory()) return [];
    return /\.tsx?$/.test(n) ? [p] : [];
  });
const productSource = sourceFiles(resolve(process.cwd(), "src/taskpane"))
  .map((p) => readFileSync(p, "utf8"))
  .join("\n");
const serverSource = sourceFiles(resolve(process.cwd(), "supabase/functions/extract-quotes"))
  .filter((p) => !/_test\.ts$/.test(p)) // Deno test helpers may print; the function itself may not
  .map((p) => readFileSync(p, "utf8"))
  .join("\n");

describe("F-014/AC-25 stage B is off and asks for nothing (committed code)", () => {
  it("QUOTES_EXCEL_AVAILABLE is false; the tab flag is off outside the test add-in build (__QUOTES_PILOT__ unset)", () => {
    expect(QUOTES_EXCEL_AVAILABLE).toBe(false);
    expect(QUOTES_AVAILABLE).toBe(false);
  });
  it("no SharePoint, Files, workbook, drive or site URL or scope exists in the pane sources", () => {
    expect(productSource).not.toMatch(
      /\/workbook|SelectedOperations|Sites\.|Files\.|\/drives?\/|\/sites\//
    );
    expect(productSource).not.toMatch(/Adicionar ao Excel/);
  });
});

describe("F-014/AC-33 hygiene: no OpenAI key or direct OpenAI call in the client, no secret in the pane", () => {
  it("the pane never calls OpenAI or holds an API key shape", () => {
    expect(productSource).not.toMatch(/api\.openai\.com|OPENAI_API_KEY|\bsk-[A-Za-z0-9_-]{8,}/);
  });
  it("the new function stores nothing and logs only through the fixed log helper", () => {
    expect(serverSource).not.toMatch(/console\.(?!log\(JSON)/); // console.log only inside _shared/log.ts, never here
    expect(serverSource).not.toMatch(/Deno\.openKv|createClient|storage\.from|\.from\(["']quotes/);
  });
});
