// @vitest-environment jsdom
// The entry cancels file drags for the page's whole life: before the workspace module loads and on the startup error
// screen (the browser would otherwise navigate to or download a dropped file).
import {waitFor} from "@testing-library/react";
import {beforeEach, expect, it, vi} from "vitest";
import {CANCELLED_FILE_DRAG, UNTOUCHED_DRAG, dragSequence} from "./drag-test-events";

const startup = vi.hoisted(() => ({mount: (): Promise<() => void> => new Promise(() => {})}));
vi.mock("../mount-workbook-workspace", () => ({mountWorkbookWorkspace: () => startup.mount()}));
beforeEach(() => {vi.resetModules(); document.body.innerHTML = '<div id="root"></div>';});

it("cancels file drags while the workspace is still starting", async () => {
  startup.mount = () => new Promise(() => {});
  await import("../main");
  expect([dragSequence(document.body, ["Files"]), dragSequence(document.body, ["text/plain"])]).toEqual([CANCELLED_FILE_DRAG, UNTOUCHED_DRAG]);
});

it("cancels file drags on the startup error screen", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  startup.mount = () => Promise.reject(Error("chunk failed"));
  await import("../main");
  const alert = await waitFor(() => {
    const shown = document.querySelector('[role="alert"]');
    expect(shown?.textContent).toBe("Unable to load spreadsheet.");
    return shown!;
  });
  expect([dragSequence(alert, ["Files"]), dragSequence(alert, ["text/plain"])]).toEqual([CANCELLED_FILE_DRAG, UNTOUCHED_DRAG]);
});
