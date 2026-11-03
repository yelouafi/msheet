// @vitest-environment jsdom
// React no longer warns about state updates after unmount, so this file records every useState setter call made by
// the hook (react is mocked for this file only; react-dom keeps the real module).
import {renderHook} from "@testing-library/react";
import {expect, it, vi} from "vitest";

const setterCalls: unknown[] = [];
vi.mock("react", async importOriginal => {
  const actual = await importOriginal<typeof import("react")>();
  const useState = (initial?: unknown) => {
    const [value, set] = actual.useState(initial);
    const recorded = actual.useCallback((next: unknown) => {setterCalls.push(next); set(next);}, []);
    return [value, recorded];
  };
  return {...actual, default: {...actual, useState}, useState};
});
// The DOM setup file already loaded the hook with the real react (preload-workspace-surfaces.ts): load it again mocked.
vi.resetModules();
const {useSessionSubmit} = await import("../kit/use-session-submit");

it.each(["resolve", "reject"] as const)("makes no state update after unmount when the submission settles (%s)", async outcome => {
  const onError = vi.fn();
  let settle!: () => void;
  const {result, unmount} = renderHook(() => useSessionSubmit({onError}));
  const running = result.current.run(() => new Promise<string>((resolve, reject) => {
    settle = () => outcome === "resolve" ? resolve("late") : reject(new Error("late"));
  }));
  // Starting a submission sets busy and clears the error while mounted.
  expect(setterCalls.length).toBeGreaterThan(0);
  unmount();
  setterCalls.length = 0;
  settle();
  expect(await running).toBeUndefined();
  expect(setterCalls).toEqual([]);
  expect(onError.mock.calls).toEqual([]);
});
