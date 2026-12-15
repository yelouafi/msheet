// @vitest-environment jsdom
import {StrictMode} from "react";
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import {WorkbookColorThemeDialog} from "../WorkbookColorThemeDialog";
afterEach(cleanup);
const id = "sheet-1";
function mount(session: ReturnType<typeof createWorkbookSession>, language: "en" | "fr" = "en") {
  const focus = document.createElement("button"); document.body.append(focus);
  let closed = false;
  const props = {session, displayLanguage: language, onClose: () => {closed = true;}, returnFocusToGrid: () => focus.focus()};
  const view = render(<StrictMode><WorkbookColorThemeDialog {...props}/></StrictMode>);
  return {...view, props, focus, closed: () => closed};
}
it("keeps all 12 custom and preset drafts detached, cancels/Esc without history and returns focus", async () => {
  const session = createWorkbookSession({}, () => {}), before = session.snapshot();
  const view = mount(session);
  expect(view.getAllByRole("textbox")).toHaveLength(12);
  expect((view.getByRole("button", {name: "Apply"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.change(view.getByLabelText("Dark 1"), {target: {value: "#c00"}});
  fireEvent.change(view.getByRole("combobox"), {target: {value: "grayscale"}});
  expect((view.getByLabelText("Accent 1") as HTMLInputElement).value).toBe("#dddddd");
  expect(session.snapshot()).toBe(before);
  // The kit ModalDialog returns focus on the next frame.
  fireEvent.click(view.getByRole("button", {name: "Cancel"})); expect(view.closed()).toBe(true); await waitFor(() => expect(document.activeElement).toBe(view.focus));
  expect(session.snapshot()).toBe(before); view.unmount(); view.focus.remove();
  const second = mount(session); fireEvent.change(second.getByLabelText("Accent 1"), {target: {value: "#123456"}});
  fireEvent.keyDown(second.getByRole("dialog"), {key: "Escape"});
  expect(second.closed()).toBe(true); await waitFor(() => expect(document.activeElement).toBe(second.focus));
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  second.unmount(); second.focus.remove(); session.dispose();
});
it("says why Apply is unavailable: an unchanged palette, then an invalid color, and nothing once it can apply", () => {
  const session = createWorkbookSession({}, () => {}), view = mount(session);
  const apply = view.getByRole("button", {name: "Apply"}) as HTMLButtonElement;
  const hint = () => apply.getAttribute("aria-describedby") ? document.getElementById(apply.getAttribute("aria-describedby")!)?.textContent : null;
  expect([apply.disabled, hint()]).toEqual([true, "Change a color to apply."]);
  const dark1 = view.getByLabelText("Dark 1");
  fireEvent.change(dark1, {target: {value: "red"}});
  expect([apply.disabled, hint()]).toEqual([true, "Fix the invalid colors to apply."]);
  fireEvent.change(dark1, {target: {value: "#c00"}});
  expect([apply.disabled, hint()]).toEqual([false, null]);
  // The draft preview's frame is neutral, not the accent color.
  expect((view.getByLabelText("Draft preview") as HTMLElement).style.borderColor).toBe("var(--color-border)");
  view.unmount(); view.focus.remove(); session.dispose();
});
it("normalizes valid custom hex and applies exactly one undo step without rewriting authored links or RGB twins", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("Linked\nRGB");
  await session.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {textColor: {kind: "theme", slot: "dk1"}}}, {row: 1, col: 0, format: {textColor: "#000000"}}]});
  const before = session.snapshot(), view = mount(session);
  fireEvent.change(view.getByLabelText("Dark 1"), {target: {value: "#C00"}});
  expect((view.getByRole("combobox") as HTMLSelectElement).value).toBe("custom");
  fireEvent.click(view.getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(view.closed()).toBe(true));
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(session.snapshot().workbook.colorTheme.colors.dk1).toBe("#cc0000");
  expect(session.snapshot().workbook.format(id, {row: 0, col: 0}).format?.textColor).toEqual({hex: "#cc0000"});
  expect(session.snapshot().workbook.format(id, {row: 1, col: 0}).format?.textColor).toEqual({hex: "#000000"});
  expect(session.snapshot().workbook.document().sheets[id].cells).toHaveLength(2);
  expect(session.snapshot().workbook.document().sheets).toEqual(before.workbook.document().sheets);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.colorTheme).toEqual(OFFICE_COLOR_THEME);
  await act(async () => {await session.redo();}); expect(session.snapshot().workbook.colorTheme.colors.dk1).toBe("#cc0000");
  view.unmount(); view.focus.remove(); session.dispose();
});
it("validates every slot, retains stale rejected draft, and permits unrelated cell edits while open", async () => {
  const session = createWorkbookSession({}, () => {}), view = mount(session);
  fireEvent.change(view.getByLabelText("Dark 1"), {target: {value: "red"}});
  expect(view.getByText("Enter a hex color such as #369 or #336699.")).toBeTruthy();
  expect(view.getByRole("textbox", {name: /Dark 1/}).getAttribute("aria-invalid")).toBe("true");
  expect((view.getByRole("button", {name: "Apply"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.change(view.getByRole("textbox", {name: /Dark 1/}), {target: {value: "#123456"}});
  await act(async () => {await session.pasteText("42");});
  await act(async () => {await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, accent1: "#00ff00"}}});});
  const before = session.snapshot(); fireEvent.click(view.getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("The workbook palette changed. Close and reopen workbook color themes."));
  expect((view.getByLabelText("Dark 1") as HTMLInputElement).value).toBe("#123456");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  view.unmount(); view.focus.remove(); session.dispose();
});
it("disables Apply after hidden-sheet protection and only warns for an active color filter", async () => {
  const session = createWorkbookSession({}, () => {}), view = mount(session);
  expect(view.queryByRole("note")).toBeNull();
  fireEvent.change(view.getByLabelText("Dark 1"), {target: {value: "#123456"}});
  await act(async () => {
    await session.execute({kind: "sheet.create", name: "Other"});
    await session.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-2"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: false, criteria: {0: {type: "color", target: "bgColor", color: "#000000"}}});
    await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
    await session.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions}});
  });
  expect(view.getByRole("note").textContent).toBe("Active color filters may change visible rows. Their criteria remain fixed colors.");
  expect(view.getByRole("status").textContent).toBe("Unprotect sheets that disallow cell formatting to change workbook colors.");
  expect((view.getByRole("button", {name: "Apply"}) as HTMLButtonElement).disabled).toBe(true);
  view.unmount(); view.focus.remove(); session.dispose();
});
it("contains keyboard focus, localizes all slots and validation in French, and applies Grayscale from the detached draft", async () => {
  const session = createWorkbookSession({}, () => {}), view = mount(session, "fr");
  expect(view.getByRole("dialog", {name: "Couleurs du thème du classeur"})).toBeTruthy();
  expect(view.getAllByRole("textbox")).toHaveLength(12);
  const first = view.getByRole("combobox"), last = view.getByRole("button", {name: "Annuler"});
  last.focus(); fireEvent.keyDown(last, {key: "Tab"}); expect(document.activeElement).toBe(first);
  first.focus(); fireEvent.keyDown(first, {key: "Tab", shiftKey: true}); expect(document.activeElement).toBe(last);
  fireEvent.change(view.getByLabelText("Lien hypertexte visité"), {target: {value: "#xyz"}});
  expect(view.getByText("Saisissez une couleur hexadécimale, par exemple #369 ou #336699.")).toBeTruthy();
  fireEvent.change(first, {target: {value: "grayscale"}});
  expect(session.snapshot().history.undoDepth).toBe(0);
  fireEvent.click(view.getByRole("button", {name: "Appliquer"}));
  await waitFor(() => expect(session.snapshot().history.undoDepth).toBe(1));
  expect(session.snapshot().workbook.colorTheme.colors.accent1).toBe("#dddddd");
  view.unmount(); view.focus.remove(); session.dispose();
});
it("pending Apply cannot double-submit or surface stale results after replacement/unmount", async () => {
  const session = createWorkbookSession({}, () => {}), replacement = createWorkbookSession({}, () => {});
  let release!: () => void; const barrier = new Promise<void>(resolve => {release = resolve;});
  const held = {...session, execute: (cmd: Parameters<typeof session.execute>[0]) => barrier.then(() => session.execute(cmd))};
  const view = mount(held); fireEvent.change(view.getByLabelText("Dark 1"), {target: {value: "#c00"}});
  fireEvent.click(view.getByRole("button", {name: "Apply"})); fireEvent.click(view.getByRole("button", {name: "Apply"}));
  expect((view.getByRole("button", {name: "Apply"}) as HTMLButtonElement).disabled).toBe(true);
  const dialog = view.getByRole("dialog"); fireEvent.keyDown(dialog, {key: "Tab"}); expect(document.activeElement).toBe(dialog);
  view.rerender(<StrictMode><WorkbookColorThemeDialog {...view.props} session={replacement}/></StrictMode>);
  expect(view.getByRole("alert").textContent).toContain("Close and reopen");
  await act(async () => {release(); await barrier;});
  await waitFor(() => expect(session.snapshot().history.undoDepth).toBe(1));
  expect(replacement.snapshot().history.undoDepth).toBe(0); expect(replacement.snapshot().workbook.colorTheme).toEqual(OFFICE_COLOR_THEME);
  expect(view.closed()).toBe(false); view.unmount(); view.focus.remove(); session.dispose(); replacement.dispose();
});
