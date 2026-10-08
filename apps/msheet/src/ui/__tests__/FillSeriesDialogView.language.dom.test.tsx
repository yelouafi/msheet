// @vitest-environment jsdom
import {cleanup, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared fill presentation must not load the legacy store.");});
import {FillSeriesDialogView} from "../FillSeriesDialogView";
import {getUiMessage} from "../ui-messages";
afterEach(cleanup);
it("renders explicit display-language changes without loading the legacy workbook store", () => {
  const props = {viewModel: {defaultDirection: "down" as const, defaultSeriesType: "date" as const, step: 1,
    directionOptions: [{direction: "down" as const, enabled: true}], rangeLabel: "A1:A4", enabled: true}, onClose: () => {}, onSubmit: () => true};
  const view = render(<FillSeriesDialogView {...props} displayLanguage="en" />);
  expect(view.getByRole("dialog", {name: getUiMessage("en", "fill.seriesDialogLabel")})).toBeDefined();
  view.rerender(<FillSeriesDialogView {...props} displayLanguage="fr" />);
  expect(view.getByRole("dialog", {name: getUiMessage("fr", "fill.seriesDialogLabel")})).toBeDefined();
  expect(view.getByTestId("fill-series-selection").textContent).toBe("A1:A4");
  expect((view.getByTestId("fill-series-type") as HTMLSelectElement).value).toBe("date");
});
