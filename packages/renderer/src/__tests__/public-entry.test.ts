import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Current public renderer must not load the retired workbook engine");});
vi.mock("@msheet/session", () => {throw Error("Current public renderer must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import * as renderer from "../index";

it("renders the current grid through the public entry without the legacy workbook engine wrapper", async () => {
  expect("createGridRuntime" in renderer).toBe(false);
  expect("createGridRendererLayoutFromSession" in renderer).toBe(false);
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("Public renderer");
    const frame = renderer.createWorkbookGridFrame(session.snapshot(), {width: 600, height: 300, scrollLeft: 0, scrollTop: 0}).frame;
    expect(frame.overlayCommandGroups[3].length).toBeGreaterThan(0);
  } finally {session.dispose();}
});
