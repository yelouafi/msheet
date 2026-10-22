// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared conditional-format controls must not load the legacy store.");});
import {UiLanguageProvider} from "../kit/ui-language";
import {WrapPicker} from "../controls/WrapPicker";
import {NumberFormatPicker} from "../controls/NumberFormatPicker";
import {getUiStrings} from "../ui-messages";
afterEach(cleanup);
it("localizes nested controls and popup menus from explicit presentation language", () => {
  const onChange = vi.fn(), settings = {locale: "en-US", functionLanguage: "en" as const, currencySymbol: "$",
    dateOrderPreference: "mdy" as const, decimalSeparator: ".", thousandsSeparator: ","};
  const content = (displayLanguage: "fr" | "en") => <UiLanguageProvider displayLanguage={displayLanguage}>
    <WrapPicker inherit value="wrap" onChange={onChange} />
    <NumberFormatPicker {...settings} testId="conditional-format-display-format-button" value={undefined} onChange={onChange} />
  </UiLanguageProvider>;
  const view = render(content("fr")), french = getUiStrings("fr").t;
  fireEvent.click(view.getByRole("button", {name: french("toolbar.textWrapping.label")}));
  expect(view.getByRole("menu", {name: french("toolbar.textWrapping.label")})).toBeTruthy();
  fireEvent.click(view.getByRole("button", {name: french("toolbar.textWrapping.label")}));
  fireEvent.click(view.getByTestId("conditional-format-display-format-button"));
  expect(view.getByRole("menu", {name: french("toolbar.numberFormatOptions")})).toBeTruthy();
  view.rerender(content("en"));
  expect(view.getByRole("menu", {name: getUiStrings("en").t("toolbar.numberFormatOptions")})).toBeTruthy();
  expect(view.getByRole("button", {name: getUiStrings("en").t("toolbar.textWrapping.label")})).toBeTruthy();
  expect(onChange).not.toHaveBeenCalled();
});
