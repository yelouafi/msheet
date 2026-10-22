// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {SheetTabColorDialogView} from "../SheetTabColorDialogView";
import {WorkbookFormattingToolbar} from "../WorkbookFormattingToolbar";
import {ChartNumberFormatField} from "../chart-editor-fields";
import {UiLanguageProvider} from "../kit/ui-language";
afterEach(cleanup);

const en = {currencySymbol: "$", locale: "en-US", functionLanguage: "en" as const, dateOrderPreference: "mdy" as const, decimalSeparator: ".", thousandsSeparator: ","};

it("preselects and rings the current tab color, normalizing its spelling", async () => {
  const view = render(<SheetTabColorDialogView model={{sheetName: "Sheet1", color: "#A8C7FA"}} displayLanguage="en" onClose={() => {}} onSubmit={() => true} />);
  const dialog = within(view.getByRole("dialog", {name: "Worksheet tab color"}));
  const radios = dialog.getAllByRole("radio");
  expect(radios).toHaveLength(46);
  const checked = radios.filter(radio => radio.getAttribute("aria-checked") === "true");
  expect(checked.map(radio => radio.getAttribute("data-color"))).toEqual(["#a8c7fa"]);
  expect(checked[0]!.className).toContain("ring-accent");
  expect(radios.filter(radio => radio.tabIndex === 0)).toEqual(checked);
  await waitFor(() => expect(document.activeElement).toBe(checked[0]));
  expect(dialog.getByRole("radio", {name: "No tab color"}).getAttribute("aria-checked")).toBe("false");
});

it("starts a color outside the palette in the custom input with no swatch checked", async () => {
  const view = render(<SheetTabColorDialogView model={{sheetName: "Sheet1", color: "#123456"}} displayLanguage="en" onClose={() => {}} onSubmit={() => true} />);
  const dialog = within(view.getByRole("dialog", {name: "Worksheet tab color"}));
  await waitFor(() => expect(document.activeElement).toBe(dialog.getByTestId("sheet-tab-color-custom")));
  expect(dialog.getAllByRole("radio").filter(radio => radio.getAttribute("aria-checked") === "true")).toHaveLength(0);
  expect((dialog.getByTestId("sheet-tab-color-custom") as HTMLInputElement).value).toBe("#123456");
});

it("keeps Apply enabled: an unchanged choice closes without a command, a cleared color applies", async () => {
  const unchangedSubmit = vi.fn(() => true), unchangedClose = vi.fn();
  const view = render(<SheetTabColorDialogView model={{sheetName: "Sheet1"}} displayLanguage="en" onClose={unchangedClose} onSubmit={unchangedSubmit} />);
  const apply = view.getByRole("button", {name: "Apply"}) as HTMLButtonElement;
  expect(apply.disabled).toBe(false);
  fireEvent.click(apply);
  await waitFor(() => expect(unchangedClose).toHaveBeenCalledTimes(1));
  expect(unchangedSubmit).not.toHaveBeenCalled();
  view.unmount();
  const submitted: Array<string | undefined> = [];
  const colored = render(<SheetTabColorDialogView model={{sheetName: "Sheet1", color: "#ff6d01"}} displayLanguage="en" onClose={() => {}}
    onSubmit={color => {submitted.push(color); return true;}} />);
  fireEvent.click(colored.getByRole("radio", {name: "No tab color"}));
  fireEvent.click(colored.getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(submitted).toEqual([undefined]));
});

it("shows an icon for every border preset and marks the current wrap mode", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.formatSelection({wrapStyle: "clip"});
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Borders"}));
  const borders = within(view.getByRole("menu", {name: "Borders"})).getAllByRole("menuitem");
  expect(borders.map(item => item.textContent)).toEqual(["All Borders", "Outside Borders", "Inside Borders", "Inner Horizontal Borders",
    "Inner Vertical Borders", "Top Border", "Right Border", "Bottom Border", "Left Border", "No Borders"]);
  expect(borders.map(item => item.querySelectorAll("svg").length)).toEqual([1, 1, 1, 1, 1, 1, 1, 1, 1, 1]);
  fireEvent.click(view.getByRole("button", {name: "Text wrapping"}));
  const wraps = within(view.getByRole("menu", {name: "Text wrapping"})).getAllByRole("menuitemradio");
  // The checked mode carries the check mark next to its own icon.
  expect(wraps.map(item => [item.textContent, item.getAttribute("aria-checked"), item.querySelectorAll("svg").length]))
    .toEqual([["Overflow", "false", 1], ["Wrap", "false", 1], ["Clip", "true", 2]]);
  view.unmount(); session.dispose();
});

it("sets chart data-label formats from the shared picker, with custom codes like the pivot measure format", async () => {
  const commits: Array<string | undefined> = [];
  const host = (value: string | undefined) => <UiLanguageProvider displayLanguage="en">
    <ChartNumberFormatField label="Label number format" testId="label-format" value={value} settings={en} onCommit={format => {commits.push(format);}} />
  </UiLanguageProvider>;
  const view = render(host(undefined));
  expect(view.getByRole("group", {name: "Label number format"})).toBeTruthy();
  expect(view.queryByTestId("label-format")).toBeNull();
  fireEvent.click(view.getByTestId("label-format-picker"));
  const items = within(document.body).getAllByRole("menuitemradio").map(item => item.textContent?.split(/\d|\$/)[0]?.trim());
  expect(items).toEqual(["Automatic", "Number", "Percent", "Scientific", "Currency", "Currency rounded"]);
  fireEvent.click(within(document.body).getByRole("menuitemradio", {name: /^Percent/}));
  expect(commits).toEqual(["0.00%"]);
  fireEvent.click(view.getByTestId("label-format-picker"));
  fireEvent.click(within(document.body).getByRole("menuitem", {name: /^Custom format/}));
  const code = view.getByTestId("label-format") as HTMLInputElement;
  fireEvent.change(code, {target: {value: "0.0%"}}); fireEvent.keyDown(code, {key: "Enter"});
  await waitFor(() => expect(commits).toEqual(["0.00%", "0.0%"]));
  view.unmount();
  // A custom code shows its entry from the start.
  const custom = render(host("$0.0"));
  expect((custom.getByTestId("label-format") as HTMLInputElement).value).toBe("$0.0");
});

it("shows a rejected preset format inline and applies it on retry", async () => {
  const commits: Array<string | undefined> = [];
  let reject = true;
  const view = render(<UiLanguageProvider displayLanguage="en"><ChartNumberFormatField label="Label number format" testId="label-format" value={undefined} settings={en}
    onCommit={format => {commits.push(format); if (reject) {reject = false; return Promise.reject(new Error("The chart changed."));} return Promise.resolve(true);}} /></UiLanguageProvider>);
  const choosePercent = () => {
    fireEvent.click(view.getByTestId("label-format-picker"));
    fireEvent.click(within(document.body).getByRole("menuitemradio", {name: /^Percent/}));
  };
  choosePercent();
  await waitFor(() => expect(view.getByText("The chart changed.")).toBeTruthy());
  expect((view.getByTestId("label-format") as HTMLInputElement).value).toBe("0.00%");
  choosePercent();
  await waitFor(() => expect(view.queryByText("The chart changed.")).toBeNull());
  expect(commits).toEqual(["0.00%", "0.00%"]);
});

it("draws each border preset's own edges solid", () => {
  const session = createWorkbookSession({}, () => {});
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Borders"}));
  const solid = (name: string) => Array.from(within(view.getByRole("menu", {name: "Borders"})).getByRole("menuitem", {name}).querySelectorAll("path"))
    .filter(path => !path.hasAttribute("stroke-dasharray")).map(path => path.getAttribute("d"));
  expect(solid("All Borders")).toEqual(["M4 4h16", "M4 20h16", "M4 4v16", "M20 4v16", "M4 12h16", "M12 4v16"]);
  expect(solid("Outside Borders")).toEqual(["M4 4h16", "M4 20h16", "M4 4v16", "M20 4v16"]);
  expect(solid("Inside Borders")).toEqual(["M4 12h16", "M12 4v16"]);
  expect(solid("Top Border")).toEqual(["M4 4h16"]);
  expect(solid("No Borders")).toEqual([]);
  view.unmount(); session.dispose();
});

it("keeps the toolbar's alignment set-only: pressing the current alignment again leaves it", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Text");
  const view = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("button", {name: "Align Center"}));
  await waitFor(() => expect(view.getByRole("button", {name: "Align Center"}).getAttribute("aria-pressed")).toBe("true"));
  const depth = session.snapshot().history.undoDepth;
  fireEvent.click(view.getByRole("button", {name: "Align Center"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.align).toBe("center"));
  expect(session.snapshot().history.undoDepth).toBe(depth);
  view.unmount(); session.dispose();
});
