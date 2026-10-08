// @vitest-environment jsdom
import {useSyncExternalStore} from "react";
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookPivotMemberOverlay} from "../WorkbookPivotMemberOverlay";
afterEach(cleanup);
it("dispatches member controls, restores focus and localizes expansion without editing source cells", async () => {
  const session = createWorkbookSession({rows: 40, cols: 20}, error => {throw error;});
  await session.pasteText("Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "city", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  const focus = vi.fn(), onError = vi.fn(), before = session.snapshot().workbook.document();
  function Host({language = "en"}: {language?: "en" | "fr"}) {
    const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
    const frame = createWorkbookGridFrame(snapshot, {width: 800, height: 400, scrollLeft: 0, scrollTop: 0});
    return <WorkbookPivotMemberOverlay models={frame.pivotMembers} displayLanguage={language} dispatchCommand={session.execute} onError={onError} returnFocusToGrid={focus} />;
  }
  const view = render(<Host />);
  fireEvent.click(view.getByRole("button", {name: "Collapse East"}));
  await waitFor(() => expect(view.getByRole("button", {name: "Expand East"}).getAttribute("aria-expanded")).toBe("false"));
  await waitFor(() => expect(focus).toHaveBeenCalledOnce());
  expect(view.getByTestId("pivot-table-member-expansion-icon").childElementCount).toBe(2);
  expect(session.snapshot().workbook.document().sheets['sheet-1'].cells).toEqual(before.sheets['sheet-1'].cells);
  view.rerender(<Host language="fr" />);
  fireEvent.click(view.getByRole("button", {name: "Développer East"}));
  await waitFor(() => expect(view.getByRole("button", {name: "Réduire East"}).getAttribute("aria-expanded")).toBe("true"));
  expect(view.getByTestId("pivot-table-member-expansion-icon").childElementCount).toBe(1);
  expect(onError).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
