// @vitest-environment jsdom
import {waitFor} from "@testing-library/react";
import {afterEach, beforeEach, expect, it, vi} from "vitest";

const mounted: string[] = [];
vi.mock("../mount-workbook-workspace", () => ({
  mountWorkbookWorkspace: async () => {mounted.push("workspace"); return () => {};},
}));

beforeEach(() => {
  vi.resetModules();
  mounted.length = 0;
  document.body.innerHTML = '<div id="root"></div>';
});
afterEach(() => {
  vi.unstubAllEnvs();
  window.history.replaceState(null, "", "/");
  document.body.innerHTML = "";
});

it("renders the dev kit gallery instead of the workbook for ?kit", async () => {
  window.history.replaceState(null, "", "/?kit");
  await import("../main");
  await waitFor(() => expect(document.querySelector('main[aria-label="Kit gallery"]')).not.toBeNull());
  expect(document.querySelectorAll("[data-testid^=kit-gallery-]")).toHaveLength(4);
  expect(mounted).toEqual([]);
});

it("ignores ?kit outside dev builds and mounts the workbook workspace", async () => {
  vi.stubEnv("DEV", false);
  window.history.replaceState(null, "", "/?kit");
  await import("../main");
  await waitFor(() => expect(mounted).toEqual(["workspace"]));
  expect(document.querySelector('main[aria-label="Kit gallery"]')).toBeNull();
});

it("mounts the workbook workspace without ?kit", async () => {
  await import("../main");
  await waitFor(() => expect(mounted).toEqual(["workspace"]));
  expect(document.querySelector('main[aria-label="Kit gallery"]')).toBeNull();
});
