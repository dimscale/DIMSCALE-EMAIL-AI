import { describe, expect, it } from "vitest";
import type { ExtractedRow } from "./quotesClient";
import {
  buildTsv,
  cells,
  formatNumber,
  HEADERS,
  needsCheck,
  textCell,
  withMessageId,
} from "./quotesRows";

const row = (o: Partial<ExtractedRow> = {}): ExtractedRow => ({
  receivedDate: "2026-12-10",
  source: "Cotação (2026-12-10)",
  coordinator: null,
  supplier: "Forn Lda",
  supplierContact: null,
  reference: "Obra 1",
  item: "Tubo",
  quantity: 2,
  unit: "un",
  unitPrice: 1234.5,
  lineTotal: 2469,
  currency: "EUR",
  vatIncluded: "não",
  deliveryTime: null,
  validity: null,
  conditions: null,
  confidence: "media",
  ...o,
});

describe("quotesRows (F-014/AC-20, AC-22, AC-23)", () => {
  it("has the 18 approved columns in order", () => {
    expect(HEADERS).toHaveLength(18);
    expect(HEADERS[0]).toBe("Data de receção");
    expect(HEADERS[6]).toBe("Quantidade");
    expect(HEADERS[15]).toBe("Origem");
    expect(HEADERS[16]).toBe("Confiança");
    expect(HEADERS[17]).toBe("ID da mensagem");
    expect(cells(withMessageId([row()], "<id@x>")[0])).toHaveLength(18);
  });

  it("builds TSV: header, tabs, newline rows, decimal comma, média, id last", () => {
    const tsv = buildTsv(withMessageId([row()], "<id@x>"));
    const lines = tsv.split("\n");
    expect(lines).toHaveLength(2);
    expect(lines[0].split("\t")).toEqual([...HEADERS]);
    const c = lines[1].split("\t");
    expect(c).toHaveLength(18);
    expect(c[6]).toBe("2");
    expect(c[8]).toBe("1234,5"); // no thousand separator, comma decimal
    expect(c[16]).toBe("média");
    expect(c[17]).toBe("<id@x>");
    expect(tsv).not.toContain("\r");
  });

  it("formats numbers without exponent or grouping", () => {
    expect(formatNumber(0.0000001)).toBe("0,0000001");
    expect(formatNumber(1000000)).toBe("1000000");
    expect(formatNumber(-5.25)).toBe("-5,25");
  });

  it("replaces tabs and newlines inside cells with a space and keeps one row per line", () => {
    const tsv = buildTsv(withMessageId([row({ item: "a\tb\nc\r\nd" })], null));
    expect(tsv.split("\n")).toHaveLength(2);
    expect(tsv.split("\n")[1].split("\t")).toHaveLength(18);
    expect(tsv).toContain("a b c  d");
  });

  it("neutralises formula injection in every text cell, including Origem, not in numbers", () => {
    const tsv = buildTsv(
      withMessageId(
        [
          row({
            supplier: '=HYPERLINK("http://evil","x")',
            item: "-2+3",
            reference: "+1",
            unit: "@SUM(A1)",
            source: "=cmd|' /C calc'!A0",
            conditions: "\t=1",
            deliveryTime: "\n=2",
            quantity: -2,
          }),
        ],
        null
      )
    );
    const c = tsv.split("\n")[1].split("\t");
    expect(c[2]).toBe(`'=HYPERLINK("http://evil","x")`);
    expect(c[5]).toBe("'-2+3");
    expect(c[4]).toBe("'+1");
    expect(c[7]).toBe("'@SUM(A1)");
    expect(c[15].startsWith("'=")).toBe(true);
    expect(c[6]).toBe("-2"); // number untouched
    expect(textCell("normal")).toBe("normal");
    expect(textCell("a-b")).toBe("a-b");
    expect(tsv.split("\n")[1].split("\t")[14]).toMatch(/^' /); // tab-first
    expect(c[12]).toMatch(/^' =2$/); // newline-first
  });

  it("marks rows whose quantity x unit price is more than 1 % away from the total", () => {
    expect(needsCheck(row())).toBe(false);
    expect(needsCheck(row({ lineTotal: 2500 }))).toBe(true);
    expect(needsCheck(row({ lineTotal: 2475 }))).toBe(false); // 0.24 %
    expect(needsCheck(row({ lineTotal: null }))).toBe(false);
  });
});
