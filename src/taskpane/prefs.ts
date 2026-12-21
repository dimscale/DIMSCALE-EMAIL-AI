/* global Office */

import type { AnalyzeAction } from "./analyzeClient";
import { STYLE_AVAILABLE, STYLE_LIMITS } from "./config";

// F-003 per-action auto-mode preferences, stored in the user's mailbox roaming settings (not browser storage).
// "autoSummary" is the pre-existing key and keeps its meaning.
const KEY: Record<AnalyzeAction, string> = {
  summarize: "autoSummary",
  reply: "autoReply",
  translate: "autoTranslate",
};
// Consent given in the first-time dialog, remembered per action (amendment (i), Q-U18).
const CONSENT: Record<AnalyzeAction, string> = {
  summarize: "autoSummaryConsent",
  reply: "autoReplyConsent",
  translate: "autoTranslateConsent",
};

/* True only for a stored boolean true; anything else (absent, "true", 1, exception, no API) is off. */
const flag = (key: string): boolean => {
  try {
    return Office.context.roamingSettings?.get(key) === true;
  } catch {
    return false;
  }
};

export const readAuto = (action: AnalyzeAction): boolean => flag(KEY[action]);
// A stored "on" (the old autoSummary = true) counts as given consent (Q-U22).
export const readConsent = (action: AnalyzeAction): boolean =>
  flag(CONSENT[action]) || flag(KEY[action]);

/* Resolves true when saved. Never rejects: a failure only means the choice lasts for this pane session.
   Turning on also records the consent (the caller only turns on after the dialog or a remembered consent). */
export function saveAuto(action: AnalyzeAction, value: boolean): Promise<boolean> {
  return new Promise((resolve) => {
    try {
      const rs = Office.context.roamingSettings;
      rs.set(KEY[action], value);
      if (value) rs.set(CONSENT[action], true);
      rs.saveAsync((r: Office.AsyncResult<void>) =>
        resolve(r?.status === Office.AsyncResultStatus.Succeeded)
      );
    } catch {
      resolve(false);
    }
  });
}

// F-014 (Q-11): one non-sensitive ISO timestamp, the start of the last successful extraction run.
const QUOTES_LAST_RUN = "quotesLastRun";
export function readQuotesLastRun(): Date | null {
  try {
    const v = Office.context.roamingSettings?.get(QUOTES_LAST_RUN);
    const d = typeof v === "string" ? new Date(v) : null;
    return d && !Number.isNaN(d.getTime()) && d.getTime() <= Date.now() ? d : null;
  } catch {
    return null;
  }
}
/* Resolves true when saved. Never rejects. */
export function saveQuotesLastRun(at: Date): Promise<boolean> {
  return new Promise((resolve) => {
    try {
      const rs = Office.context.roamingSettings;
      rs.set(QUOTES_LAST_RUN, at.toISOString());
      rs.saveAsync((r: Office.AsyncResult<void>) =>
        resolve(r?.status === Office.AsyncResultStatus.Succeeded)
      );
    } catch {
      resolve(false);
    }
  });
}

// F-016: the one key "replyStyle". Tolerant read: a wrong type means "no style", never an exception.
export type ReplyStyle = {
  text?: string; // absent after Apagar
  on: boolean; // absent in storage means on
  learnedAt?: string;
  edited: boolean;
  lastTry?: string;
  notified: boolean;
};
const STYLE_KEY = "replyStyle";
// Mirrors the server: invisible and format characters removed, other control characters (not newline) become a space.
export const normalizeStyleText = (t: string): string =>
  t
    .replace(/\r\n?/g, "\n")
    .replace(/[\p{Cf}\p{Default_Ignorable_Code_Point}]/gu, "")
    .replace(/\p{Cc}/gu, (c) => (c === "\n" ? c : " "))
    .trim();
export const isValidStyleText = (t: unknown): t is string => {
  if (typeof t !== "string") return false;
  const n = normalizeStyleText(t);
  return n !== "" && n.length <= STYLE_LIMITS.maxText && !/[<>]/.test(n);
};
const iso = (v: unknown) => (typeof v === "string" && !Number.isNaN(Date.parse(v)) ? v : undefined);

export function readStyle(): ReplyStyle {
  const none: ReplyStyle = { on: true, edited: false, notified: false };
  try {
    const v = Office.context.roamingSettings?.get(STYLE_KEY);
    if (!v || typeof v !== "object" || Array.isArray(v)) return none;
    const o = v as Record<string, unknown>;
    // A flag that is present but not a boolean means a corrupt object: no style.
    for (const k of ["on", "edited", "notified"])
      if (o[k] !== undefined && typeof o[k] !== "boolean") return none;
    return {
      ...(isValidStyleText(o.text) ? { text: normalizeStyleText(o.text) } : {}),
      on: o.on !== false,
      ...(iso(o.learnedAt) ? { learnedAt: iso(o.learnedAt) } : {}),
      edited: o.edited === true,
      ...(iso(o.lastTry) ? { lastTry: iso(o.lastTry) } : {}),
      notified: o.notified === true,
    };
  } catch {
    return none;
  }
}
/* Resolves true when saved. Never rejects. A failed save is undone in memory, so it never takes effect. */
export function saveStyle(st: ReplyStyle): Promise<boolean> {
  return new Promise((resolve) => {
    let undo = () => {};
    try {
      const rs = Office.context.roamingSettings;
      const prev = rs.get(STYLE_KEY);
      undo = () => {
        try {
          if (prev === undefined || prev === null) rs.remove?.(STYLE_KEY);
          else rs.set(STYLE_KEY, prev);
        } catch {
          // nothing more to do
        }
      };
      rs.set(STYLE_KEY, st);
      rs.saveAsync((r: Office.AsyncResult<void>) => {
        const ok = r?.status === Office.AsyncResultStatus.Succeeded;
        if (!ok) undo();
        resolve(ok);
      });
    } catch {
      undo();
      resolve(false);
    }
  });
}
/* The text a reply request carries: only with the feature built in, the switch on and a valid text. */
export function readActiveStyle(): string | undefined {
  if (!STYLE_AVAILABLE) return undefined;
  const st = readStyle();
  return st.on && st.text ? st.text : undefined;
}
