import * as React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, render, screen, waitFor } from "@testing-library/react";

const h = vi.hoisted(() => ({ on: false }));
vi.mock("./config", async (orig) => {
  const real = await orig<typeof import("./config")>();
  return Object.defineProperty({ ...real }, "QUOTES_AVAILABLE", { get: () => h.on, enumerable: true });
});
vi.mock("./BackendStatus", () => ({ default: () => <div role="status">stub</div> }));
vi.mock("./auth", () => ({ getTokenSilent: vi.fn(), isNaaSupported: () => true, signIn: vi.fn() }));
vi.mock("./backend", () => ({ callWhoami: vi.fn() }));
import App from "./App";
import { getTokenSilent } from "./auth";
import { callWhoami } from "./backend";
import { QUOTES_AVAILABLE, QUOTES_EXCEL_AVAILABLE } from "./config";

beforeEach(() => {
  (globalThis as any).Office = {
    CoercionType: { Text: "text" },
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    EventType: { ItemChanged: "itemChanged" },
    context: {
      requirements: { isSetSupported: () => true },
      roamingSettings: { get: () => undefined, set: vi.fn(), saveAsync: vi.fn() },
      mailbox: { item: null, addHandlerAsync: vi.fn(), removeHandlerAsync: vi.fn() },
    },
  };
  (getTokenSilent as any).mockReset().mockResolvedValue({ kind: "token", token: "T" });
  (callWhoami as any).mockReset();
});
afterEach(cleanup);

describe("Consultas tab visibility (F-014 decision 12, AC-25)", () => {
  it("the committed flags are off", async () => {
    await expect(vi.importActual<typeof import("./config")>("./config")).resolves.toMatchObject({
      QUOTES_AVAILABLE: false,
      QUOTES_EXCEL_AVAILABLE: false,
    });
    expect(QUOTES_EXCEL_AVAILABLE).toBe(false);
  });

  it("flag off: no tab and whoami is not called by the tab logic", async () => {
    h.on = false;
    render(<App />);
    expect(screen.queryByRole("tab", { name: "Consultas" })).toBeNull();
    await new Promise((r) => setTimeout(r, 10));
    expect(callWhoami).not.toHaveBeenCalled();
    expect(QUOTES_AVAILABLE).toBe(false);
  });

  it("flag on and quotes true: the tab is shown", async () => {
    h.on = true;
    (callWhoami as any).mockResolvedValue({ kind: "ok", name: "C", quotes: true });
    render(<App />);
    await waitFor(() => expect(screen.getByRole("tab", { name: "Consultas" })).toBeTruthy());
  });

  it("flag on but quotes false or missing: no tab", async () => {
    h.on = true;
    (callWhoami as any).mockResolvedValue({ kind: "ok", name: "C" });
    render(<App />);
    await waitFor(() => expect(callWhoami).toHaveBeenCalled());
    await new Promise((r) => setTimeout(r, 10));
    expect(screen.queryByRole("tab", { name: "Consultas" })).toBeNull();
  });
});
