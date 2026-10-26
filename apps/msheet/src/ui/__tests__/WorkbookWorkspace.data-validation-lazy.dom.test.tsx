// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";

// The panel module loads lazily; the target is the selection when the command ran, not when loading finished.
const gate = vi.hoisted(() => {let release!: () => void; const ready = new Promise<void>(done => {release = done;}); return {ready, release};});
vi.mock("../WorkbookDataValidationPanel", async importOriginal => {await gate.ready; return importOriginal();});
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});

it("captures the target when Data validation runs, before the panel has loaded", async () => {
  mockGridLayout();
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} onError={() => {}} />);
  try {
    runAppMenuCommand(view.container, "data-validation");
    act(() => session.select("sheet-1", {activeCell: {row: 8, col: 1}, ranges: [{start: {row: 8, col: 1}, end: {row: 8, col: 1}}]}));
    expect(view.queryByRole("complementary", {name: "Data validation"})).toBeNull();
    await act(async () => {gate.release();});
    const panel = await view.findByRole("complementary", {name: "Data validation"});
    await waitFor(() => expect(within(panel).getByTestId("panel-target").textContent).toBe("Applies to B2 · Sheet1"));
    fireEvent.change(within(panel).getByTestId("data-validation-source-kind"), {target: {value: "checkbox"}});
    fireEvent.click(within(panel).getByRole("button", {name: "Save"}));
    await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules?.map(rule => rule.ranges))
      .toEqual([[{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]]));
  } finally {await act(async () => {view.unmount(); controller.dispose(); session.dispose();});}
});
