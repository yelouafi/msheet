// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared conditional-format controls must not load the legacy store.");});
import {ConditionalFormatLanguageProvider} from "../conditional-format-ui-language";
import {ConditionalWrapPicker} from "../conditional-format-wrap-picker";
import {ConditionalDisplayFormatPicker} from "../conditional-format-display-format-picker";
import {getUiStrings} from "../ui-messages";
afterEach(cleanup);
it("localizes nested controls and popup menus from explicit presentation language", () => {
  const onChange = vi.fn(), settings = {locale: "en-US", functionLanguage: "en" as const, currencySymbol: "$",
    dateOrderPreference: "mdy" as const, decimalSeparator: ".", thousandsSeparator: ","};
  const content = (displayLanguage: "fr" | "en") => <ConditionalFormatLanguageProvider displayLanguage={displayLanguage}>
    <ConditionalWrapPicker value="wrap" onChange={onChange} />
    <ConditionalDisplayFormatPicker {...settings} value={undefined} onChange={onChange} />
  </ConditionalFormatLanguageProvider>;
  const view = render(content("fr")), french = getUiStrings("fr").t;
  fireEvent.click(view.getByRole("button", {name: french("toolbar.textWrapping.label")}));
  expect(view.getByRole("menu", {name: french("toolbar.textWrapping.options")})).toBeTruthy();
  fireEvent.click(view.getByRole("button", {name: french("toolbar.textWrapping.label")}));
  fireEvent.click(view.getByTestId("conditional-format-display-format-button"));
  expect(view.getByRole("menu", {name: french("toolbar.numberFormatOptions")})).toBeTruthy();
  view.rerender(content("en"));
  expect(view.getByRole("menu", {name: getUiStrings("en").t("toolbar.numberFormatOptions")})).toBeTruthy();
  expect(view.getByRole("button", {name: getUiStrings("en").t("toolbar.textWrapping.label")})).toBeTruthy();
  expect(onChange).not.toHaveBeenCalled();
});
