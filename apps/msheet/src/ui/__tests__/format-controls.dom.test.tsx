// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {useState} from "react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {AlignmentButtons} from "../controls/AlignmentButtons";
import {WorkbookFormattingToolbar} from "../WorkbookFormattingToolbar";
import {ConditionalFormatRegularStyleToolbar} from "../conditional-format-regular-style-toolbar";
import {UiLanguageProvider} from "../kit/ui-language";
import type {CellFormat, CellWrapStyle} from "../spreadsheet-ui-session";
afterEach(cleanup);

/** The conditional-format editor's style row over a local draft, as the rule form holds it. */
function RuleStyleHost({decimalSeparator}: {decimalSeparator: string}) {
  const [fontSize, setFontSize] = useState<number>(), [fontFamily, setFontFamily] = useState<string>();
  const [wrapStyle, setWrapStyle] = useState<CellWrapStyle>(), [align, setAlign] = useState<CellFormat["align"]>();
  const [verticalAlign, setVerticalAlign] = useState<CellFormat["verticalAlign"]>();
  const [bold, setBold] = useState(false), [italic, setItalic] = useState(false), [underline, setUnderline] = useState(false), [strike, setStrike] = useState(false);
  return <UiLanguageProvider displayLanguage="en"><ConditionalFormatRegularStyleToolbar currencySymbol="€" customColors={[]} dateOrderPreference="dmy"
    decimalSeparator={decimalSeparator} thousandsSeparator=" " displayFormat={undefined} fillColor={undefined} textColor={undefined} fontFamily={fontFamily} fontSize={fontSize}
    functionLanguage="en" locale="fr-FR" horizontalAlign={align} verticalAlign={verticalAlign} wrapStyle={wrapStyle}
    styleBold={bold} styleItalic={italic} styleUnderline={underline} styleStrikethrough={strike}
    clearReferenceTarget={() => {}} onRememberCustomColor={() => {}} setDisplayFormat={() => {}} setFillColor={() => {}} setTextColor={() => {}}
    setFontFamily={setFontFamily} setFontSize={setFontSize} setWrapStyle={setWrapStyle}
    setStyleBold={setBold} setStyleItalic={setItalic} setStyleUnderline={setUnderline} setStyleStrikethrough={setStrike}
    toggleHorizontalAlign={next => setAlign(current => current === next ? undefined : next)}
    toggleVerticalAlign={next => setVerticalAlign(current => current === next ? undefined : next)} />
    <output data-testid="rule-font-size">{fontSize ?? "unset"}</output></UiLanguageProvider>;
}

const optionTexts = (select: HTMLElement) => Array.from((select as HTMLSelectElement).options).map(option => option.textContent);
const menuItems = (root: HTMLElement) => within(root).getAllByRole("menuitemradio", {hidden: true}).map(item => [item.textContent, item.getAttribute("aria-checked")]);

it("renders the same font family, wrap and alignment choices in the toolbar and the rule editor", async () => {
  const session = createWorkbookSession({settings: {locale: "fr-FR"}}, () => {});
  const toolbar = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  const rule = render(<RuleStyleHost decimalSeparator="," />);
  const toolbarFonts = optionTexts(within(toolbar.container).getByRole("combobox", {name: "Font family"}));
  const ruleFonts = optionTexts(within(rule.container).getByRole("combobox", {name: "Font family"}));
  expect(toolbarFonts).toHaveLength(27);
  expect(toolbarFonts.slice(0, 3)).toEqual(["Default", "Arial", "Amatic SC"]);
  expect(ruleFonts).toEqual(toolbarFonts);

  fireEvent.click(within(toolbar.container).getByRole("button", {name: "Text wrapping"}));
  fireEvent.click(within(rule.container).getByRole("button", {name: "Text wrapping"}));
  const [toolbarMenu, ruleMenu] = [toolbar.container, rule.container].map(root => within(root).getByRole("menu", {name: "Text wrapping"}));
  // The current mode is checked; the rule editor adds "Automatic" (leave the cell's own mode).
  expect(menuItems(toolbarMenu!)).toEqual([["Overflow", "true"], ["Wrap", "false"], ["Clip", "false"]]);
  expect(menuItems(ruleMenu!)).toEqual([["Automatic", "true"], ["Overflow", "false"], ["Wrap", "false"], ["Clip", "false"]]);
  fireEvent.click(within(ruleMenu!).getByRole("menuitemradio", {name: "Clip"}));
  fireEvent.click(within(rule.container).getByRole("button", {name: "Text wrapping"}));
  expect(menuItems(within(rule.container).getByRole("menu", {name: "Text wrapping"}))).toEqual([["Automatic", "false"], ["Overflow", "false"], ["Wrap", "false"], ["Clip", "true"]]);

  const aligns = ["Align left", "Align center", "Align right"];
  expect(aligns.map(name => within(toolbar.container).getByRole("button", {name}).getAttribute("aria-pressed"))).toEqual(["false", "false", "false"]);
  fireEvent.click(within(rule.container).getByRole("button", {name: "Align center"}));
  expect(aligns.map(name => within(rule.container).getByRole("button", {name}).getAttribute("aria-pressed"))).toEqual(["false", "true", "false"]);
  expect(["Align top", "Align middle", "Align bottom"].map(name => within(rule.container).getAllByRole("button", {name}).length)).toEqual([1, 1, 1]);
  toolbar.unmount(); session.dispose();
});

it("validates typed font sizes identically in the toolbar and the rule editor (fr decimal comma)", async () => {
  const session = createWorkbookSession({settings: {locale: "fr-FR"}}, () => {});
  const toolbar = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  const rule = render(<RuleStyleHost decimalSeparator="," />);
  const toolbarInput = within(toolbar.container).getByRole("textbox", {name: "Font size"}) as HTMLInputElement;
  const ruleInput = within(rule.container).getByRole("textbox", {name: "Font size"}) as HTMLInputElement;
  const cellSize = () => session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.fontSize ?? "unset";
  const type = async (input: HTMLInputElement, text: string) => {
    await act(async () => {fireEvent.change(input, {target: {value: text}}); fireEvent.keyDown(input, {key: "Enter"});});
  };
  const outcomes: Record<string, Array<[string | number, string]>> = {toolbar: [], rule: []};
  for (const [text, expectedSize] of [["500", 72], ["0", 72], ["abc", 72], ["10,5", 11], ["10.5", 11], ["", "unset"]] as const) {
    await type(toolbarInput, text);
    await waitFor(() => expect(cellSize()).toBe(expectedSize));
    outcomes.toolbar!.push([cellSize(), toolbarInput.value]);
    await type(ruleInput, text);
    const ruleSize = within(rule.container).getByTestId("rule-font-size").textContent!;
    outcomes.rule!.push([ruleSize === "unset" ? ruleSize : Number(ruleSize), ruleInput.value]);
  }
  expect(outcomes.toolbar).toEqual([[72, "72"], [72, "72"], [72, "72"], [11, "11"], [11, "11"], ["unset", "13"]]);
  expect(outcomes.rule).toEqual(outcomes.toolbar);
  toolbar.unmount(); session.dispose();
});

it("bounds the steps the same way: at the maximum only decrease is offered", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.formatSelection({fontSize: 72});
  const toolbar = render(<WorkbookFormattingToolbar session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  const rule = render(<RuleStyleHost decimalSeparator="." />);
  const ruleInput = within(rule.container).getByRole("textbox", {name: "Font size"});
  await act(async () => {fireEvent.change(ruleInput, {target: {value: "72"}}); fireEvent.keyDown(ruleInput, {key: "Enter"});});
  const steps = (root: HTMLElement) => ["Decrease font size", "Increase font size"].map(name => (within(root).getByRole("button", {name}) as HTMLButtonElement).disabled);
  expect(steps(toolbar.container)).toEqual([false, true]);
  expect(steps(rule.container)).toEqual([false, true]);
  fireEvent.click(within(rule.container).getByRole("button", {name: "Decrease font size"}));
  expect(within(rule.container).getByTestId("rule-font-size").textContent).toBe("71");
  // Escape drops a draft without committing it.
  fireEvent.change(ruleInput, {target: {value: "30"}}); fireEvent.keyDown(ruleInput, {key: "Escape"});
  expect([(ruleInput as HTMLInputElement).value, within(rule.container).getByTestId("rule-font-size").textContent]).toEqual(["71", "71"]);
  toolbar.unmount(); session.dispose();
});


it("offers only three inactive alignment buttons for an imported centre-across value", () => {
  function Host() {
    const [align, setAlign] = useState<CellFormat["align"]>("centerAcrossSelection");
    return <UiLanguageProvider displayLanguage="en"><AlignmentButtons axis="horizontal" value={align} onSelect={setAlign} /></UiLanguageProvider>;
  }
  const view = render(<Host />), buttons = within(view.container).getAllByRole("button");
  expect(buttons).toHaveLength(3);
  expect(buttons.map(button => [button.getAttribute("title"), button.getAttribute("aria-pressed")]))
    .toEqual([["Align left", "false"], ["Align center", "false"], ["Align right", "false"]]);
  fireEvent.click(within(view.container).getByRole("button", {name: "Align center"}));
  expect(buttons.map(button => button.getAttribute("aria-pressed"))).toEqual(["false", "true", "false"]);
});
