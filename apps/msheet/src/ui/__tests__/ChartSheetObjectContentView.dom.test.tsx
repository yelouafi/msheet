// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared chart content must not load the legacy store.");});
import {createChartRenderViewModel} from "@msheet/charts";
import {ChartSheetObjectContentView} from "../ChartSheetObjectContentView";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookChartOverlay} from "../WorkbookChartOverlay";
import {getUiStrings} from "../ui-messages";
afterEach(cleanup);
it("renders localized empty chart states without the legacy store", () => {
  const object = {id: "chart-1", chartViewModel: null};
  const view = render(<ChartSheetObjectContentView object={object} displayLanguage="fr" />);
  expect(view.getByTestId("chart-empty-state").textContent).toContain(getUiStrings("fr").t("chartEditor.pickSourceRange"));
  view.rerender(<ChartSheetObjectContentView object={object} displayLanguage="en" />);
  expect(view.getByTestId("chart-empty-state").textContent).toContain(getUiStrings("en").t("chartEditor.pickSourceRange"));
});
it("renders supplied chart geometry and dispatches live overlay pivot commands with explicit language", async () => {
  const session = createWorkbookSession({rows: 20, cols: 15}, () => {});
  try {
    expect((await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Revenue", zIndex: 1,
      anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 400, height: 300}, chart: {title: "Revenue"},
    }})).status).toBe("committed");
    const frame = createWorkbookGridFrame(session.snapshot(), {width: 1000, height: 700, scrollLeft: 0, scrollTop: 0});
    const charts = frame.charts;
    if (charts.readError !== null) throw new Error(charts.readError);
    expect(charts.objects).toHaveLength(1);
    const command = {kind: "session.openPivotChartReport" as const, pivotId: "pivot-1", objectId: "object-1", sheetId: "sheet-1", expectedRevision: 1};
    const openPivotReport = vi.fn(), selectObject = vi.fn(), applyAnchor = vi.fn(async () => {});
    // Supplied presentation fixture preserves the retired content test's exact
    // data and field command. Workspace pivot tests cover real report derivation.
    const object = {...charts.objects[0], selected: false,
      chartViewModel: createChartRenderViewModel({chart: {title: "Revenue"}, fallbackTitle: "Chart",
        data: {categories: ["Jan", "Feb"], series: [{name: "Sales", values: [10, 20]}]}}),
      pivotFields: {objectId: "object-1", pivotTableId: "pivot-1", pivotTableName: "Summary", sourceId: "source-1",
        fields: [{id: "field-1", area: "axis" as const, isFiltered: false, label: "Month", command}]}};
    const props = {frame, applyAnchor, openPivotReport, selectObject, deleteObject: vi.fn(), returnFocusToGrid: vi.fn()};
    const view = render(<WorkbookChartOverlay {...props} model={{...charts, objects: [object]}} displayLanguage="fr" />);
    expect(view.getByText("Revenue")).toBeTruthy(); expect(view.getByText("Jan")).toBeTruthy();
    const name = getUiStrings("fr").t("pivotChart.openField", {label: "Month", name: "Summary"});
    expect(view.getAllByTestId("pivot-chart-fields-object-1")).toHaveLength(1);
    const field = view.getByRole("button", {name});
    fireEvent.pointerDown(field, {button: 0, pointerId: 1, clientX: 10, clientY: 10});
    fireEvent.click(field);
    expect(openPivotReport).toHaveBeenCalledExactlyOnceWith(command);
    expect(selectObject).not.toHaveBeenCalled(); expect(applyAnchor).not.toHaveBeenCalled();
    view.rerender(<WorkbookChartOverlay {...props} model={{...charts, objects: [{...object,
      pivotFields: {...object.pivotFields, fields: object.pivotFields.fields.map(field => ({...field, command: null}))},
    }]}} displayLanguage="fr" />);
    const disabled = view.getByRole("button", {name}) as HTMLButtonElement;
    expect(disabled.disabled).toBe(true); fireEvent.click(disabled); expect(openPivotReport).toHaveBeenCalledTimes(1);
  } finally {session.dispose();}
});
