// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared chart content must not load the legacy store.");});
import {createChartRenderViewModel} from "@msheet/charts";
import {ChartSheetObjectContentView} from "../ChartSheetObjectContentView";
import {getUiStrings} from "../ui-messages";
afterEach(cleanup);
it("renders localized empty chart states without the legacy store", () => {
  const dispatch = vi.fn(), object = {id: "chart-1", chartViewModel: null};
  const view = render(<ChartSheetObjectContentView object={object} displayLanguage="fr" dispatchCommand={dispatch} />);
  expect(view.getByTestId("chart-empty-state").textContent).toContain(getUiStrings("fr").t("chartEditor.pickSourceRange"));
  view.rerender(<ChartSheetObjectContentView object={object} displayLanguage="en" dispatchCommand={dispatch} />);
  expect(view.getByTestId("chart-empty-state").textContent).toContain(getUiStrings("en").t("chartEditor.pickSourceRange"));
  expect(dispatch).not.toHaveBeenCalled();
});
it("renders supplied chart geometry and dispatches pivot field commands with explicit language", () => {
  const command = {kind: "session.openPivotChartReport" as const, pivotId: "pivot-1", objectId: "chart-1", sheetId: "sheet-1", expectedRevision: 1}, dispatch = vi.fn();
  const object = {id: "chart-1", chartViewModel: createChartRenderViewModel({chart: {title: "Revenue"}, fallbackTitle: "Chart",
    data: {categories: ["Jan", "Feb"], series: [{name: "Sales", values: [10, 20]}]}}),
    pivotChartReadModel: {objectId: "chart-1", pivotTableId: "pivot-1", pivotTableName: "Summary", sourceId: "source-1",
      fields: [{id: "field-1", area: "axis" as const, isFiltered: false, label: "Month", command}]}};
  const view = render(<ChartSheetObjectContentView object={object} displayLanguage="fr" dispatchCommand={dispatch} />);
  expect(view.getByText("Revenue")).toBeTruthy(); expect(view.getByText("Jan")).toBeTruthy();
  fireEvent.click(view.getByRole("button", {name: getUiStrings("fr").t("pivotChart.openField", {label: "Month", name: "Summary"})}));
  expect(dispatch).toHaveBeenCalledWith(command);
  view.rerender(<ChartSheetObjectContentView object={{...object, pivotChartReadModel: {...object.pivotChartReadModel,
    fields: object.pivotChartReadModel.fields.map(field => ({...field, command: null}))}}} displayLanguage="fr" dispatchCommand={dispatch} />);
  const button = view.getByRole("button", {name: getUiStrings("fr").t("pivotChart.openField", {label: "Month", name: "Summary"})}) as HTMLButtonElement;
  expect(button.disabled).toBe(true); fireEvent.click(button); expect(dispatch).toHaveBeenCalledTimes(1);
});
