// QA (F-016) contract test: the exact request shapes the pane sends (src/taskpane/styleClient.ts, analyzeClient.ts)
// must pass the real parsePayload of handler.ts; the shapes the spec forbids must not. No OpenAI, no Entra.
import { assert, assertFalse, assertEquals } from "@std/assert";
import { parsePayload } from "./handler.ts";

const sample = (i: number) => `Bom dia, segue o ponto de situação número ${i} do projeto, obrigado.`.padEnd(1000, "x");
// The pane's learnStyle body, built the same way: samples joined by "\n---\n", empty subject, name and domain.
const paneStyleBody = (samples: string[]) => ({
  action: "style",
  subject: "",
  fromName: "",
  fromDomain: "",
  body: samples.join("\n---\n"),
});

Deno.test("F-016/contract: the pane's style body (10 x 1,000 characters) is accepted", () => {
  const body = paneStyleBody(Array.from({ length: 10 }, (_, i) => sample(i)));
  assert(body.body.length <= 12000);
  assert(parsePayload(body) !== null);
  assertEquals(Object.keys(body).sort(), ["action", "body", "fromDomain", "fromName", "subject"]);
});

Deno.test("F-016/contract: 3 samples (the pane's minimum) are accepted; a blank body is not", () => {
  assert(parsePayload(paneStyleBody([sample(1), sample(2), sample(3)])) !== null);
  assertFalse(parsePayload({ ...paneStyleBody([]), body: "" }) !== null);
  assertFalse(parsePayload({ ...paneStyleBody([]), body: "   \n " }) !== null);
});

Deno.test("F-016/contract: a style body over 12,000 characters is 422 (the pane never sends one)", () => {
  assertFalse(parsePayload(paneStyleBody(Array.from({ length: 13 }, (_, i) => sample(i)))) !== null);
});

Deno.test("F-016/contract: a sender field on the style action is 422 (the pane sends empty strings)", () => {
  for (const k of ["subject", "fromName", "fromDomain"]) {
    assertFalse(parsePayload({ ...paneStyleBody([sample(1)]), [k]: "x" }) !== null, k);
  }
  assertFalse(parsePayload({ ...paneStyleBody([sample(1)]), language: "pt" }) !== null);
  assertFalse(parsePayload({ ...paneStyleBody([sample(1)]), style: "x" }) !== null);
});

Deno.test("F-016/contract: a reply with the pane's style key (instruction and draft included) is accepted", () => {
  const base = { action: "reply", subject: "RE: x", fromName: "", fromDomain: "", body: "Pode confirmar?", language: "pt", tone: "none", style: "Tratamento por tu, frases curtas." };
  assert(parsePayload(base) !== null);
  assert(parsePayload({ ...base, instruction: "mais curto", draft: "Sim." }) !== null);
  assert(parsePayload({ ...base, style: "a".repeat(1000) }) !== null); // the pane's maximum
});

Deno.test("F-016/contract: a reply style over 1,000 characters, or with < or >, is 422 (the pane caps at 1,000 and blocks markup)", () => {
  const base = { action: "reply", subject: "RE: x", fromName: "", fromDomain: "", body: "Pode confirmar?", language: "pt", tone: "none" };
  assertFalse(parsePayload({ ...base, style: "a".repeat(1001) }) !== null);
  assertFalse(parsePayload({ ...base, style: "a<b" }) !== null);
  assertFalse(parsePayload({ ...base, style: "b>c" }) !== null);
});

Deno.test("F-016/contract: a reply style that the server reduces to blank is 422 (the pane must not store such a text)", () => {
  const base = { action: "reply", subject: "RE: x", fromName: "", fromDomain: "", body: "Pode confirmar?", language: "pt", tone: "none" };
  assertFalse(parsePayload({ ...base, style: "\u200B" }) !== null);
  assertFalse(parsePayload({ ...base, style: "\u0007" }) !== null);
});

Deno.test("F-016/contract: the pane's stored text (normalised, trimmed) stays within the server's rules", () => {
  // A text with a line break and a tab is accepted; CRLF is normalised by the server, not rejected.
  const base = { action: "reply", subject: "RE: x", fromName: "", fromDomain: "", body: "Pode confirmar?", language: "pt", tone: "none" };
  const r = parsePayload({ ...base, style: "Linha um.\r\nLinha dois.\tfim" });
  assert(r !== null);
  assertEquals((r as { style?: string }).style, "Linha um.\nLinha dois. fim");
});
