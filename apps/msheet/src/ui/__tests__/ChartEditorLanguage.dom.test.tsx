// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared chart editor fields must not load the legacy store.");});
import {ChartEditorLanguageProvider} from "../chart-editor-ui-language";
import {ChartValueAxisAdvancedOptions} from "../chart-editor-fields";
import {getUiStrings} from "../ui-messages";
afterEach(cleanup);
it("uses explicit language for chart axis controls and dispatches unchanged semantic patches", () => {
  const onUpdate = vi.fn();
  const view = render(<ChartEditorLanguageProvider displayLanguage="fr"><ChartValueAxisAdvancedOptions axis={{minimum: 0, maximum: 100}} testIdPrefix="axis" onUpdate={onUpdate} /></ChartEditorLanguageProvider>);
  expect(view.getByText(getUiStrings("fr").t("chartEditor.logarithmicScale"))).toBeTruthy();
  fireEvent.click(view.getByTestId("axis-logarithmic")); expect(onUpdate).toHaveBeenLastCalledWith({logarithmic: true});
  fireEvent.change(view.getByTestId("axis-number-format"), {target: {value: "0.00"}}); fireEvent.blur(view.getByTestId("axis-number-format"));
  expect(onUpdate).toHaveBeenLastCalledWith({numberFormat: "0.00"});
  view.rerender(<ChartEditorLanguageProvider displayLanguage="en"><ChartValueAxisAdvancedOptions axis={{minimum: 0, maximum: 100}} testIdPrefix="axis" onUpdate={onUpdate} /></ChartEditorLanguageProvider>);
  expect(view.getByText("Logarithmic scale")).toBeTruthy(); expect(onUpdate).toHaveBeenCalledTimes(2);
});
