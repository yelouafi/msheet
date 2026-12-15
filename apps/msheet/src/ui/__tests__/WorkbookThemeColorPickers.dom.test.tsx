// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import {WorkbookFontColorControls} from "../WorkbookFontColorControls";
import {WorkbookBorderStylePopover} from "../WorkbookBorderStyleControls";
import {TriggeredPopover} from "./popover-test-host";
afterEach(cleanup);
const id = "sheet-1", at = {row: 0, col: 0};
function mount(session: ReturnType<typeof createWorkbookSession>, language: "en" | "fr" = "en") {
  return render(<><WorkbookFontColorControls session={session} displayLanguage={language} onOutcome={() => {}} onError={() => {}} />
    <TriggeredPopover testId="workbook-border-style-controls" label="Border options">{props =>
    <WorkbookBorderStylePopover session={session} displayLanguage={language} onError={() => {}} onReturnFocus={() => {}} {...props} />}</TriggeredPopover></>);
}
it("authors all three raw theme roles, preserves stroke, refreshes palette previews and keeps explicit RGB twins concrete", async () => {
  const session = createWorkbookSession({}, () => {}), view = mount(session);
  for (const [trigger, field] of [["Text color", "textColor"], ["Background color", "bgColor"]] as const) {
    fireEvent.click(view.getByRole("button", {name: trigger}));
    const menu = await view.findByRole("menu");
    expect(within(menu).getAllByRole("menuitemradio")).toHaveLength(141);
    fireEvent.click(within(menu).getByRole("menuitemradio", {name: "Theme colors: Dark 1, Tint +50% (0.499984740745262)"}));
    await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
    expect(session.snapshot().workbook.cell(id, at)?.format?.[field]).toEqual({kind: "theme", slot: "dk1", tint: 0.499984740745262});
  }
  fireEvent.click(view.getByTestId("workbook-border-style-controls-trigger"));
  fireEvent.change(view.getByRole("combobox", {name: "Border thickness"}), {target: {value: "double"}});
  const history = session.snapshot().history;
  fireEvent.click(view.getByRole("button", {name: "Border color"}));
  fireEvent.click(within(await view.findByRole("menu")).getByRole("menuitemradio", {name: "Theme colors: Dark 1, Tint +50% (0.499984740745262)"}));
  await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
  expect(session.snapshot().history).toBe(history);
  expect(session.snapshot().borderStyle).toEqual({color: {kind: "theme", slot: "dk1", tint: 0.499984740745262}, width: 3, lineStyle: "double"});
  await act(async () => {await session.applyBorderPreset("outer");});
  expect(Object.keys(session.snapshot().workbook.sheet(id).borderEdges)).toHaveLength(4);
  expect(session.snapshot().workbook.sheet(id).borderEdges["h:0:0"].end?.style).toEqual(session.snapshot().borderStyle);
  await act(async () => {await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#808080"}}});});
  fireEvent.click(view.getByRole("button", {name: "Text color"}));
  let menu = await view.findByRole("menu");
  expect(within(menu).getByRole("menuitemradio", {name: "Theme colors: Dark 1, Tint +50% (0.499984740745262)"}).style.backgroundColor).toBe("rgb(191, 191, 191)");
  expect(within(menu).getAllByRole("menuitemradio").filter(item => item.getAttribute("aria-checked") === "true")).toHaveLength(1);
  expect(document.activeElement).toBe(within(menu).getByRole("menuitemradio", {name: "Theme colors: Dark 1, Tint +50% (0.499984740745262)"}));
  fireEvent.change(within(menu).getByRole("textbox", {name: "RGB color"}), {target: {value: "#bfbfbf"}});
  fireEvent.submit(within(menu).getByRole("textbox").closest("form")!);
  await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
  expect(session.snapshot().workbook.cell(id, at)?.format?.textColor).toBe("#bfbfbf");
  expect(session.snapshot().workbook.customColors).toEqual(["#bfbfbf"]);
  fireEvent.click(view.getByRole("button", {name: "Text color"})); menu = await view.findByRole("menu");
  expect(within(menu).getAllByRole("menuitemradio").filter(item => item.getAttribute("aria-checked") === "true").map(item => item.getAttribute("aria-label"))).toEqual(["Use text color #bfbfbf"]);
  fireEvent.keyDown(menu, {key: "Escape"});
  await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
  await act(async () => {await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: session.snapshot().workbook.colorTheme,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}});});
  expect(session.snapshot().workbook.cell(id, at)?.format?.textColor).toBe("#bfbfbf");
  expect(session.snapshot().workbook.format(id, at).format?.bgColor).toEqual({hex: "#9f9f9f"});
  view.unmount(); session.dispose();
});
it("shows inherited arbitrary tint in French, cancels with focus, resets overrides and blocks protected controls", async () => {
  const seed = createWorkbookSession({}, () => {});
  const loaded = loadWorkbookSession({...seed.snapshot().workbook.document(), defaultTextColor: {kind: "theme", slot: "dk1", tint: 0.123456789}}, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session, view = mount(session, "fr"), before = session.snapshot();
  const trigger = view.getByRole("button", {name: "Couleur du texte"});
  fireEvent.click(trigger); let menu = await view.findByRole("menu");
  expect(menu.textContent).toContain("Valeur par défaut héritée: Couleurs du thème: Sombre 1, Teinte +12% (0.123456789)");
  const first = within(menu).getAllByRole("menuitemradio")[0]; first.focus();
  fireEvent.keyDown(first, {key: "ArrowRight"});
  expect(document.activeElement).toBe(within(menu).getAllByRole("menuitemradio")[1]);
  fireEvent.keyDown(menu, {key: "Escape"});
  await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
  expect(document.activeElement).toBe(trigger); expect(session.snapshot()).toBe(before);
  await act(async () => {await session.formatSelection({textColor: "#ff0000", bgColor: "#00ff00"});});
  for (const title of ["Couleur du texte", "Couleur d'arrière-plan"]) {
    fireEvent.click(view.getByRole("button", {name: title})); menu = await view.findByRole("menu");
    fireEvent.click(within(menu).getByRole("button", {name: "Réinitialiser"}));
    await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
  }
  expect(session.snapshot().workbook.cell(id, at)?.format).toBeUndefined();
  expect(session.snapshot().workbook.defaultTextColor).toEqual({kind: "theme", slot: "dk1", tint: 0.123456789});
  await act(async () => {await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions}});});
  // The border color picker lives in the border options popover.
  fireEvent.click(view.getByTestId("workbook-border-style-controls-trigger"));
  for (const name of ["Couleur du texte", "Couleur d'arrière-plan", "Couleur de bordure"]) expect((view.getByRole("button", {name}) as HTMLButtonElement).disabled || !!view.getByRole("button", {name}).closest("fieldset[disabled]")).toBe(true);
  view.unmount(); session.dispose(); seed.dispose();
});
it("retains a rejected theme choice and explicit RGB draft without publishing or remembering", async () => {
  const session = createWorkbookSession({}, () => {}), before = session.snapshot();
  const rejected = {...session, execute: async () => ({status: "rejected" as const, code: "stale", message: "La sélection a changé."})};
  const view = mount(rejected, "fr");
  fireEvent.click(view.getByRole("button", {name: "Couleur du texte"}));
  const menu = await view.findByRole("menu"), input = within(menu).getByRole("textbox", {name: "Couleur RVB"});
  fireEvent.change(input, {target: {value: "incorrect"}});
  expect(within(menu).getByRole("alert").textContent).toBe("Saisissez une couleur hexadécimale, par exemple #369 ou #336699.");
  expect((within(menu).getByRole("button", {name: "Appliquer"}) as HTMLButtonElement).disabled).toBe(true);
  expect(session.snapshot()).toBe(before);
  fireEvent.change(input, {target: {value: "#123456"}});
  fireEvent.click(within(menu).getByRole("menuitemradio", {name: "Couleurs du thème: Accent 1"}));
  await waitFor(() => expect(within(menu).getByRole("alert").textContent).toBe("La sélection a changé."));
  expect((input as HTMLInputElement).value).toBe("#123456");
  expect(view.getByRole("menu")).toBe(menu); expect(session.snapshot()).toBe(before);
  expect(session.snapshot().workbook.customColors).toEqual([]); view.unmount(); session.dispose();
});

it("applies a concrete RGB border twin through the picker without retaining its equal-looking theme identity or changing the stroke", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#205080"}}});
  session.goTo("F7"); session.setBorderStyle({color: {kind: "theme", slot: "dk1", tint: 0.499984740745262}, width: 3, lineStyle: "double"});
  await session.applyBorderPreset("outer"); session.goTo("G7");
  const view = mount(session);
  fireEvent.click(view.getByTestId("workbook-border-style-controls-trigger"));
  fireEvent.click(view.getByRole("button", {name: "Border color"}));
  const menu = await view.findByRole("menu"), input = within(menu).getByRole("textbox", {name: "RGB color"});
  expect((input as HTMLInputElement).value).toBe("#72a7dc");
  fireEvent.keyDown(document.activeElement!, {key: "End"});
  expect(document.activeElement).toBe(within(menu).getByRole("button", {name: "Reset"}));
  input.focus(); expect(document.activeElement).toBe(input);
  fireEvent.change(input, {target: {value: "#72A7DC"}}); fireEvent.submit(input.closest("form")!);
  await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
  expect(session.snapshot().borderStyle).toEqual({color: "#72a7dc", width: 3, lineStyle: "double"});
  expect(session.snapshot().workbook.customColors).toEqual(["#72a7dc"]);
  await act(async () => {await session.applyBorderPreset("outer");});
  expect(Object.keys(session.snapshot().workbook.sheet(id).borderEdges)).toHaveLength(7);
  const edges = [["h:6:6", "end"], ["h:7:6", "start"], ["v:6:6", "end"], ["v:7:6", "start"]] as const;
  for (const [key, owner] of edges) expect(session.snapshot().workbook.sheet(id).borderEdges[key][owner]?.style).toEqual({color: "#72a7dc", width: 3, lineStyle: "double"});
  fireEvent.click(view.getByRole("button", {name: "Border color"}));
  const reopened = await view.findByRole("menu");
  expect(within(reopened).getAllByRole("menuitemradio").filter(item => item.getAttribute("aria-checked") === "true").map(item => item.getAttribute("aria-label"))).toEqual(["RGB color: #72a7dc"]);
  fireEvent.keyDown(reopened, {key: "Escape"});
  await act(async () => {await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: session.snapshot().workbook.colorTheme,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#808080"}}});});
  for (const [key, owner] of edges) expect(session.snapshot().workbook.resolvedBorders(id)[key][owner]?.style.color).toEqual({hex: "#72a7dc"});
  expect(session.snapshot().workbook.resolvedBorders(id)["v:6:6"].start?.style.color).toEqual({hex: "#bfbfbf"});
  view.unmount(); session.dispose();
});
