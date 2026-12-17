// F-014: rows, the 18 columns, the "verificar" cross-check and the TSV copy. Pure, no I/O.
import type { ExtractedRow } from "./quotesClient";

export type QuoteRow = ExtractedRow & { internetMessageId: string | null }; // the id never leaves the pane

// Approved order (spec decision 5).
export const HEADERS = [
  "Data de receção",
  "Coordenador",
  "Fornecedor",
  "Contacto do fornecedor",
  "Referência / obra",
  "Artigo / material",
  "Quantidade",
  "Unidade",
  "Preço unitário",
  "Total da linha",
  "Moeda",
  "IVA incluído",
  "Prazo de entrega",
  "Validade da proposta",
  "Condições (pagamento e outras)",
  "Origem",
  "Confiança",
  "ID da mensagem",
] as const;

const CONFIDENCE_TEXT = { alta: "alta", media: "média", baixa: "baixa" } as const;

export const withMessageId = (rows: ExtractedRow[], id: string | null): QuoteRow[] =>
  rows.map((r) => ({ ...r, internetMessageId: id }));

/* quantity x unit price against the line total: more than 1 % apart. No silent correction. */
export function needsCheck(r: ExtractedRow): boolean {
  const { quantity: q, unitPrice: p, lineTotal: t } = r;
  if (q === null || p === null || t === null) return false;
  const expected = q * p;
  return Math.abs(expected - t) > 0.01 * Math.max(Math.abs(expected), Math.abs(t));
}

// Decimal comma, no thousand separators (user decision Q-2).
export const formatNumber = (n: number) =>
  n.toLocaleString("en-US", { useGrouping: false, maximumFractionDigits: 10 }).replace(".", ",");

type Cell = string | number | null;
export const cells = (r: QuoteRow): Cell[] => [
  r.receivedDate,
  r.coordinator,
  r.supplier,
  r.supplierContact,
  r.reference,
  r.item,
  r.quantity,
  r.unit,
  r.unitPrice,
  r.lineTotal,
  r.currency,
  r.vatIncluded,
  r.deliveryTime,
  r.validity,
  r.conditions,
  r.source,
  CONFIDENCE_TEXT[r.confidence],
  r.internetMessageId,
];

/* Formula injection: a text cell that Excel could read as a formula gets a leading '.
   Checked on the original first character and on the first non-blank one (newlines become spaces). */
export function textCell(t: string): string {
  const flat = t.replace(/[\t\r\n]/g, " ");
  const risky = /^[=+\-@\t\r"]/.test(t) || /^[=+\-@"]/.test(flat.trimStart());
  return risky ? `'${flat}` : flat;
}

const toText = (c: Cell) =>
  c === null ? "" : typeof c === "number" ? formatNumber(c) : textCell(c);

export function buildTsv(rows: QuoteRow[]): string {
  return [HEADERS.join("\t"), ...rows.map((r) => cells(r).map(toText).join("\t"))].join("\n");
}
