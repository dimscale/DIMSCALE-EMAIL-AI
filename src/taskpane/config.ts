// Non-secret config only (F-002/AC-16).
export const TENANT_ID = "c4333a40-3082-416f-80a2-dd502b43f30f"; // DIMSCALE tenant, from public OpenID metadata
export const CLIENT_ID = "d157a20c-8820-43ad-8dbf-174a5cade5ea"; // Entra app "DIMSCALE AI Email Assistant"
export const FUNCTION_URL = "https://qepzpkseyzclxnqguqta.supabase.co/functions/v1/whoami";
export const SETTINGS_URL =
  "https://qepzpkseyzclxnqguqta.supabase.co/functions/v1/auto-reply-settings";
export const ANALYZE_URL = "https://qepzpkseyzclxnqguqta.supabase.co/functions/v1/analyze-message";
export const EXTRACT_URL = "https://qepzpkseyzclxnqguqta.supabase.co/functions/v1/extract-quotes";

export const AUTHORITY = `https://login.microsoftonline.com/${TENANT_ID}`;
export const SCOPES = [`api://${CLIENT_ID}/access_as_user`, "profile"];

export const isConfigured = () =>
  !TENANT_ID.startsWith("00000000") &&
  !CLIENT_ID.startsWith("00000000") &&
  !FUNCTION_URL.includes("PROJECT-REF");

// F-003 auto mode (summary, reply, translate switches). ON by the user's decision of 2026-11-02, D5 still open with the DPO.
// Kill (pane side): set to false and merge; no switch renders and nothing runs, whatever roamingSettings holds.
export const AUTO_MODE_AVAILABLE = true;

// F-014 "Consultas" tab (supplier quote extraction). Off in committed code until the user turns it on (plan step 15).
// The tab also needs whoami.quotes === true (server allow-list).
declare const __QUOTES_PILOT__: boolean | undefined; // set by webpack DefinePlugin: true only in the test add-in build (dev branch)
// F-014 pilot (user 2026-12-17): on in the test add-in only; the server allow-list EXTRACT_ALLOWED_OIDS (whoami.quotes) decides who sees the tab.
export const QUOTES_AVAILABLE: boolean =
  typeof __QUOTES_PILOT__ !== "undefined" && __QUOTES_PILOT__ === true;
// F-016 "O meu estilo": same build-time rule as QUOTES_AVAILABLE (true only in the test add-in build).
declare const __STYLE_PILOT__: boolean | undefined;
export const STYLE_AVAILABLE: boolean =
  typeof __STYLE_PILOT__ !== "undefined" && __STYLE_PILOT__ === true;
// Reply and forward subject prefixes (matched before a colon, case- and accent-insensitively) and automatic-reply markers.
export const STYLE_SUBJECT_PREFIXES = ["re", "res", "enc", "fw", "fwd", "tr", "aw", "wg"];
export const STYLE_AUTOREPLY_MARKERS = [
  "automatic reply",
  "resposta automatica",
  "autoreply",
  "out of office",
];
export const STYLE_LIMITS = {
  maxSamples: 10,
  minSamples: 3,
  minChars: 40,
  sampleChars: 1000,
  maxReads: 30,
  inFlight: 2,
  pageSize: 50,
  maxPages: 3,
  lookbackDays: 180,
  refreshDays: 30,
  retryHours: 24,
  maxText: 1000,
};
// Stage B (append to the team SharePoint Excel): flag only, no stage B code yet.
export const QUOTES_EXCEL_AVAILABLE = false;
export const TENANT_DOMAINS = ["dimscale.com"]; // internal senders are not candidates (subdomains included)
// Matched case- and accent-insensitively against the subject.
export const QUOTE_SUBJECT_KEYWORDS = [
  "consulta",
  "cotação",
  "orçamento",
  "proposta",
  "pedido de preço",
  "RFQ",
  "quote",
];
// Pane copy of the extract-quotes limits (spec decisions 2-4). Sizes in bytes; base64 sizes are counted as base64 characters.
export const QUOTES_LIMITS = {
  maxEmails: 50,
  maxRangeDays: 31,
  defaultRangeDays: 7,
  pageSize: 50,
  maxPages: 5,
  bodyChars: 12000,
  subjectChars: 200,
  fromNameChars: 100,
  fromDomainChars: 253,
  fileNameChars: 120,
  filesPerEmail: 3,
  fileBytes: 4 * 1024 * 1024, // decoded, judged by the Graph size
  requestBase64: 8 * 1024 * 1024,
  runBase64: 40 * 1024 * 1024,
  emailsInFlight: 2,
};
