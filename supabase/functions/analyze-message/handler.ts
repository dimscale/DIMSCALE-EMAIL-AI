import type { JWTVerifyGetKey } from "jose";
import { ANALYZE_BODY_LIMIT, type AiConfig, type AiFail, type DraftInput } from "../_shared/ai.ts";
import type { Db } from "../_shared/db.ts";
import type { Config } from "../_shared/entra.ts";
import { log, type LogFields } from "../_shared/log.ts";
import { sha256Hex } from "../_shared/safe.ts";
import { validateStateful } from "../_shared/stateful.ts";
import { generateReply, LANGUAGES, type ReplyOpts, type Revise, TONE_OPTIONS } from "./replyOptions.ts";
import { generateClassified } from "./classified.ts";
import { generateSummary, hasLink } from "./summary.ts";
import { generateStyle } from "./style.ts";
import { generateTranslation, type Target, TARGETS } from "./translate.ts";

const FN = "analyze-message";
const MAX_RAW = 64 * 1024; // 12,000 body + 2,000 draft + 2,000 instruction + 1,000 style in 3-byte UTF-8 (~48 KB) plus JSON overhead
const MAX_CAP = 1_000_000;
// shortcut: effort and token cap are constants, not env (spec decision 9); make them env only if the user asks.
const EFFORT = "low", MAX_OUTPUT_TOKENS = 2000, TRANSLATE_MAX_OUTPUT_TOKENS = 12000; // a 12,000-character translation needs room (reasoning included)
// F-003 (n), user 2026-12-21: replies and revisions use medium reasoning; summary and translate keep "low".
// shortcut: 38 s fits the pane's 40 s abort without a pane deploy; raise both if replies time out.
const REPLY_AI = { reasoningEffort: "medium", maxOutputTokens: 6000, timeoutMs: 38_000 };

/** Body as text, or null when over `max` bytes: Content-Length is checked first, then a byte counter stops an unlabelled stream. */
async function readCapped(req: Request, max: number): Promise<string | null> {
  if (Number(req.headers.get("Content-Length") ?? 0) > max) return null;
  const reader = req.body?.getReader(), dec = new TextDecoder();
  let text = "", total = 0;
  while (reader) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.byteLength;
    if (total > max) {
      await reader.cancel();
      return null;
    }
    text += dec.decode(value, { stream: true });
  }
  return text + dec.decode();
}

type Payload = DraftInput & ({ action: "summarize"; output?: "summary" | "classified" } | { action: "reply"; opts: ReplyOpts; revise?: Revise; style?: string } | { action: "translate"; target: Target } | { action: "style" });

/** Strict payload validation per action (AC-3, AC-35). Returns null when invalid. Lengths are UTF-16 units, like the pane. */
export function parsePayload(raw: unknown): Payload | null {
  if (typeof raw !== "object" || raw === null || Array.isArray(raw)) return null;
  const b = raw as Record<string, unknown>;
  const { action, body, fromDomain, fromName, subject, language, tone, targetLanguage } = b;
  const extra = action === "reply" ? ["language", "tone", "instruction", "draft", "style"] : action === "translate" ? ["targetLanguage"] : action === "summarize" ? ["output"] : [];
  const keys = Object.keys(b);
  const base = ["action", "body", "fromDomain", "fromName", "subject"];
  if (!base.every((k) => keys.includes(k)) || keys.some((k) => !base.includes(k) && !extra.includes(k))) return null;
  if (action === "translate" && !keys.includes("targetLanguage")) return null;
  if (typeof body !== "string" || typeof fromDomain !== "string" || typeof fromName !== "string" || typeof subject !== "string") return null;
  if (subject.length > 200 || fromName.length > 100 || fromDomain.length > 253 || !/^[^\s@<>]*$/.test(fromDomain)) return null;
  if (body.length > ANALYZE_BODY_LIMIT || body.trim() === "") return null;
  const input = { body, fromDomain, fromName, subject };
  if (action === "summarize") {
    if (!keys.includes("output")) return { action, ...input };
    return b.output === "summary" || b.output === "classified" ? { action, ...input, output: b.output } : null;
  }
  if (action === "reply") {
    const l = keys.includes("language") ? language : "match", t = keys.includes("tone") ? tone : "none";
    if (!(LANGUAGES as readonly unknown[]).includes(l) || !(TONE_OPTIONS as readonly unknown[]).includes(t)) return null;
    const opts = { language: l as ReplyOpts["language"], tone: t as ReplyOpts["tone"] };
    let style: { style: string } | Record<string, never> = {};
    if (keys.includes("style")) { // F-016: optional, same normalisation as the instruction
      if (typeof b.style !== "string") return null;
      // invisible characters are dropped first, so zero-width or control characters alone count as blank (M1, L1)
      const s = b.style.replace(/[\p{Cf}\p{Default_Ignorable_Code_Point}]/gu, "").replace(/\r\n?/g, "\n").replace(/[^\P{Cc}\n]+/gu, " ").trim();
      if (s === "" || s.length > 1000 || /[<>]/.test(s)) return null;
      style = { style: s };
    }
    const hasI = keys.includes("instruction"), hasD = keys.includes("draft");
    if (hasI !== hasD) return null; // both or none (AC-53)
    if (!hasI) return { action, ...input, opts, ...style };
    const { instruction, draft } = b;
    if (typeof instruction !== "string" || typeof draft !== "string") return null;
    const ins = instruction.trim();
    const blank = (x: string) => x.replace(/\p{Cf}/gu, "").trim() === ""; // zero-width chars alone are blank
    if (ins.length > 2000 || draft.length > 2000 || blank(ins) || blank(draft)) return null;
    // Newlines are kept (multi-line box); CRLF is normalised, every other control character becomes a space.
    return { action, ...input, opts, ...style, revise: { instruction: ins.replace(/\r\n?/g, "\n").replace(/[^\P{Cc}\n]+/gu, " "), draft } };
  }
  if (action === "style") return fromName === "" && fromDomain === "" && subject === "" ? { action, ...input } : null; // F-016: samples only, no sender data
  if (action === "translate") {
    if (typeof targetLanguage !== "string" || !Object.hasOwn(TARGETS, targetLanguage) || fromName !== "" || fromDomain !== "") return null;
    return { action, ...input, target: targetLanguage as Target };
  }
  return null;
}

const posInt = (raw: string | undefined, dflt: number) => (raw !== undefined && /^\d+$/.test(raw.trim()) && Number(raw) > 0 && Number(raw) <= MAX_CAP ? Number(raw) : dflt);

export async function handle(
  req: Request, cfg: Config | null, keySet: JWTVerifyGetKey | null, db: Db | null,
  env: (k: string) => string | undefined = () => undefined, fetchFn: typeof fetch = fetch,
): Promise<Response> {
  const t0 = Date.now(), id = crypto.randomUUID();
  let reason = "ok", logAction: LogFields["action"], rt: number | undefined;
  const origin = req.headers.get("Origin");
  const cors: Record<string, string> = { Vary: "Origin" };
  if (cfg && origin && cfg.allowedOrigins.includes(origin)) cors["Access-Control-Allow-Origin"] = origin;
  const json = (body: unknown, status: number) => new Response(JSON.stringify(body), { status, headers: { ...cors, "Content-Type": "application/json" } });
  const aiFail = (r: AiFail) => {
    const why = r.why ? { why: r.why } : {};
    if (r.reason === "ai_unavailable") {
      reason = r.why ? `ai_unavailable_${r.why}` : r.reason; // fixed vocabulary (http_<status>, timeout, network), never content
      return json({ ok: false, error: "ai_unavailable", retryable: r.retryable, ...why }, 503);
    }
    reason = r.why ? `ai_output_${r.why}` : r.reason; // fixed vocabulary (WHY_CODES, badbody), never content
    return json({ ok: false, error: "ai_output_invalid", ...why }, 502);
  };

  const res = await (async (): Promise<Response> => {
    if (!cfg || !keySet || !db) {
      reason = "not_configured";
      return json({ ok: false, error: "server_error" }, 500);
    }
    if (req.method === "OPTIONS") {
      reason = "preflight";
      return new Response(null, { status: 204, headers: { ...cors, "Access-Control-Allow-Headers": "authorization, content-type", "Access-Control-Allow-Methods": "POST, OPTIONS", ...(cors["Access-Control-Allow-Origin"] ? { "Access-Control-Max-Age": "7200" } : {}) } });
    }
    if (req.method !== "POST") {
      reason = "method";
      return json({ ok: false, error: "method_not_allowed" }, 405);
    }
    const m = /^Bearer ([^\s]+)$/.exec(req.headers.get("Authorization") ?? "");
    const auth = m ? await validateStateful(m[1], keySet, cfg) : "no_bearer";
    if (typeof auth === "string") {
      reason = auth;
      return json({ ok: false, error: "unauthorized" }, 401);
    }
    if ("unavailable" in auth) {
      reason = "jwks_unavailable";
      return json({ ok: false, error: "server_error" }, 503);
    }
    let payload: Payload | null = null;
    try {
      const text = await readCapped(req, MAX_RAW);
      if (text !== null) payload = parsePayload(JSON.parse(text));
    } catch { /* invalid JSON or unreadable body */ }
    if (!payload) {
      reason = "payload_invalid";
      return json({ ok: false, error: "payload_invalid" }, 422);
    }
    logAction = payload.action;
    if (env("ANALYZE_DISABLED")?.trim() === "true") {
      reason = "disabled";
      return json({ ok: false, error: "disabled" }, 503);
    }
    const apiKey = env("OPENAI_API_KEY")?.trim() ?? "", model = env("OPENAI_MODEL")?.trim() ?? "";
    if (!apiKey || !model) {
      reason = "ai_not_configured";
      return json({ ok: false, error: "ai_not_configured" }, 503);
    }
    let slot: boolean;
    try {
      slot = await db.analyzeTake(await sha256Hex(auth.oid), posInt(env("ANALYZE_DAILY_CAP_PER_USER"), 50), posInt(env("ANALYZE_DAILY_CAP_GLOBAL"), 1500));
    } catch {
      reason = "db_error";
      return json({ ok: false, error: "server_error" }, 503);
    }
    if (!slot) {
      reason = "cap_reached";
      return json({ ok: false, error: "cap_reached" }, 429);
    }
    const ai: AiConfig = {
      apiKey, model, maxOutputTokens: MAX_OUTPUT_TOKENS, reasoningEffort: EFFORT,
      ...(env("OPENAI_SERVICE_TIER")?.trim() === "fast" ? { serviceTier: "fast" as const } : {}),
      onReasoningTokens: (n) => { rt = n; },
    };
    const action = payload.action;
    if (payload.action === "summarize") {
      const { action: _a, output, ...input } = payload;
      const r = await (output === "classified" ? generateClassified : generateSummary)(input, ai, fetchFn);
      return r.ok ? json({ ok: true, action, summary: r.summary }, 200) : aiFail(r);
    }
    if (payload.action === "translate") {
      const { action: _a, target, ...input } = payload;
      const r = await generateTranslation(input, target, { ...ai, maxOutputTokens: TRANSLATE_MAX_OUTPUT_TOKENS }, fetchFn);
      return r.ok ? json({ ok: true, action, translation: r.translation }, 200) : aiFail(r);
    }
    if (payload.action === "style") {
      const { action: _a, ...input } = payload;
      const r = await generateStyle(input, { ...ai, ...REPLY_AI }, fetchFn);
      return r.ok ? json({ ok: true, action, style: r.style }, 200) : aiFail(r);
    }
    const { action: _a, opts, revise, style, ...input } = payload;
    const r = await generateReply(input, opts, { ...ai, ...REPLY_AI }, fetchFn, revise, style);
    if (r.ok && hasLink(r.reply)) {
      reason = "ai_output_link"; // fixed reason, never the content
      return json({ ok: false, error: "ai_output_invalid", why: "link" }, 502);
    }
    return r.ok ? json({ ok: true, action, reply: r.reply }, 200) : aiFail(r);
  })();
  log({ fn: FN, id, method: req.method, status: res.status, reason, ms: Date.now() - t0, action: logAction, rt });
  return res;
}
