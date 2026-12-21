/* global fetch, AbortController, AbortSignal, setTimeout, clearTimeout */
// F-016: the one backend call of the learning run. Resolves the style text or null; every failure is silent.
import { ANALYZE_URL } from "./config";
import { isValidStyleText, normalizeStyleText } from "./prefs";

export async function learnStyle(
  token: string,
  samples: string[],
  signal?: AbortSignal
): Promise<string | null> {
  if (signal?.aborted) return null;
  const ctrl = new AbortController();
  const onAbort = () => ctrl.abort();
  signal?.addEventListener("abort", onAbort);
  const timer = setTimeout(() => ctrl.abort(), 40000);
  try {
    // Nothing from the mail except the sample text: no subject, address, id or date.
    const res = await fetch(ANALYZE_URL, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        action: "style",
        subject: "",
        fromName: "",
        fromDomain: "",
        body: samples.join("\n---\n"),
      }),
      signal: ctrl.signal,
    });
    if (!res.ok) return null;
    const b = await res.json().catch(() => null);
    const t = b?.ok === true && b.action === "style" ? b.style : null;
    return isValidStyleText(t) ? normalizeStyleText(t) : null;
  } catch {
    return null;
  } finally {
    signal?.removeEventListener("abort", onAbort);
    clearTimeout(timer);
  }
}
