// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";

// The panel module loads lazily; the first new name refers to the selection when the command ran, not when loading finished.
const gate = vi.hoisted(() => {let release!: () => void; const ready = new Promise<void>(done => {release = done;}); return {ready, release};});
vi.mock("../WorkbookNamedRangePanel", async importOriginal => {await gate.ready; return importOriginal();});
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});

it("captures the selection when Named range manager runs, before the panel has loaded", async () => {
  mockGridLayout();
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 2}}]});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} onError={() => {}} />);
  try {
    runAppMenuCommand(view.container, "named-range-manager");
    act(() => session.select("sheet-1", {activeCell: {row: 8, col: 4}, ranges: [{start: {row: 8, col: 4}, end: {row: 8, col: 4}}]}));
    expect(view.queryByRole("complementary", {name: "Named range manager"})).toBeNull();
    await act(async () => {gate.release();});
    const panel = await view.findByRole("complementary", {name: "Named range manager"});
    const reference = within(panel).getByTestId("named-range-reference") as HTMLInputElement;
    await waitFor(() => expect(reference.value).toBe("='Sheet1'!$B$2:$C$3"));
    expect(within(panel).getByTestId("panel-target").textContent).toBe("New name");
    fireEvent.change(within(panel).getByTestId("named-range-name"), {target: {value: "Captured"}});
    fireEvent.click(within(panel).getByTestId("named-range-save"));
    await waitFor(() => expect(session.snapshot().workbook.namedRanges[getNamedRangeStorageKey("Captured")])
      .toMatchObject({sheetId: "sheet-1", start: {row: 1, col: 1}, end: {row: 2, col: 2}}));
  } finally {await act(async () => {view.unmount(); controller.dispose(); session.dispose();});}
});
