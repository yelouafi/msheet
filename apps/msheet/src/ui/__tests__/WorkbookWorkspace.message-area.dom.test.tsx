// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
import {runAppMenuCommand, runFinderCommand} from "./workbook-toolbar-test-helpers";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Message area tests must not load the legacy store.");});

// docs/ui-shell.md "Shell layout": one message area under the formula bar, priority save failure > errors > validation >
// file warnings > information; a save failure stays until a retry succeeds.
describe("workspace message area", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, () => {}); controller = new WorkbookInteractionController(session, () => {});});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); vi.restoreAllMocks(); vi.useRealTimers();});
  type Props = Partial<ComponentProps<typeof WorkbookWorkspace>>;
  const element = (props: Props = {}) => <WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} {...props} />;
  const area = (view: ReturnType<typeof render>) => view.getByTestId("workbook-message-area");
  const warnRule = () => session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
    allowBlank: true, invalidBehavior: "warn", condition: {kind: "list", source: {kind: "literal", values: ["A"]}}}});
  const xlsxWarnings = {fileName: "Report.xlsx", operation: "open" as const, diagnostics: [{code: "tables-and-filters", message: "One filter exported.", sheetName: "Sales"}]};

  it("keeps a save failure through a deferred retry that fails again, and clears it only on a confirmed save", async () => {
    const onRetrySave = vi.fn(), props = {onRetrySave};
    const view = render(element({...props, persistenceState: "error"}));
    const retry = () => within(view.getByTestId("workbook-save-failure")).getByRole("button", {name: "Retry save"}) as HTMLButtonElement;
    // The header shows plain text; the banner carries the only Retry button.
    expect(view.getByTestId("workbook-save-state").textContent).toBe("Save failed");
    expect(within(view.container.querySelector("header")!).queryAllByRole("button", {name: "Retry save"})).toHaveLength(0);
    expect(view.getAllByRole("button", {name: "Retry save"})).toHaveLength(1);
    fireEvent.click(retry()); expect(onRetrySave).toHaveBeenCalledTimes(1);
    view.rerender(element({...props, persistenceState: "saving"}));
    expect(area(view).dataset.tier).toBe("saveFailure");
    expect(retry().disabled).toBe(true);
    expect(view.getByTestId("workbook-save-state").textContent).toBe("Saving…");
    view.rerender(element({...props, persistenceState: "error"}));
    expect(retry().disabled).toBe(false);
    fireEvent.click(retry()); expect(onRetrySave).toHaveBeenCalledTimes(2);
    view.rerender(element({...props, persistenceState: "saving"}));
    expect(view.getByTestId("workbook-save-failure").textContent).toBe("Changes could not be saved locallyRetry save");
    view.rerender(element({...props, persistenceState: "saved"}));
    expect(view.queryByTestId("workbook-save-failure")).toBeNull();
    expect(view.queryByTestId("workbook-message-area")).toBeNull();
  });

  it("cycles through queued notices with a keyboard-reachable '+N more' button inside the banner", async () => {
    await warnRule();
    const user = userEvent.setup(), view = render(element({persistenceState: "error", onRetrySave: () => {}, fileNotice: xlsxWarnings}));
    await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "B"}]});});
    const more = () => view.getByRole("button", {name: /^Show next message/});
    expect(area(view).dataset.tier).toBe("saveFailure");
    expect(more().textContent).toBe("+2 more");
    expect(more().getAttribute("aria-label")).toBe("Show next message (2 more)");
    expect(view.getByTestId("workbook-save-failure").contains(more())).toBe(true);
    // Order on the right of the banner: action, then the queue control.
    expect(Array.from(view.getByTestId("workbook-save-failure").querySelectorAll("button")).map(button => button.textContent)).toEqual(["Retry save", "+2 more"]);
    more().focus(); await user.keyboard("{Enter}");
    expect(area(view).dataset.tier).toBe("validation");
    expect(within(view.getByTestId("workbook-validation-feedback")).getAllByRole("button").map(button => button.getAttribute("aria-label") ?? button.textContent))
      .toEqual(["Dismiss notification", "Show next message (2 more)"]);
    more().focus(); await user.keyboard("{Enter}");
    expect(area(view).dataset.tier).toBe("warning");
    expect(view.getByTestId("workbook-file-warnings").textContent).toContain("Sales: One filter exported.");
    more().focus(); await user.keyboard("{Enter}");
    expect(area(view).dataset.tier).toBe("saveFailure");
  });

  it("floats the message area over the grid's top edge, so a notice never moves or resizes the grid", async () => {
    const view = render(element());
    const host = view.getByTestId("workbook-grid-host"), region = view.getByTestId("workbook-grid-region");
    const layout = () => ({
      shell: Array.from(view.getByTestId("workbook-workspace").children).map(child => child.tagName + (child.getAttribute("data-testid") ?? "")),
      region: Array.from(region.children).map(child => child.getAttribute("data-testid")),
      host: host.parentElement, hostStyle: host.getAttribute("style"), hostClass: host.className,
    });
    const before = layout();
    expect(view.queryByTestId("workbook-message-area")).toBeNull();
    view.rerender(element({persistenceState: "error", onRetrySave: () => {}}));
    const shown = area(view);
    expect(layout()).toEqual(before);
    // The banner lives in the absolutely positioned layer over the grid region, outside the grid host's flow.
    const overlay = view.getByTestId("workbook-message-layer");
    expect(overlay.contains(shown)).toBe(true);
    expect(host.contains(shown)).toBe(false);
    expect([overlay.parentElement, overlay.style.position]).toEqual([region, "absolute"]);
    expect(overlay.className).toContain("pointer-events-none");
    // Appearing does not take focus from the grid.
    expect(shown.contains(document.activeElement)).toBe(false);
    view.rerender(element({persistenceState: "saved"}));
    expect(view.queryByTestId("workbook-message-area")).toBeNull();
    expect(layout()).toEqual(before);
  });

  it("offers Retry save in the header only while the save failure waits behind another notice", async () => {
    const onRetrySave = vi.fn(), user = userEvent.setup();
    const view = render(element({persistenceState: "error", onRetrySave, fileNotice: xlsxWarnings}));
    const header = () => within(view.container.querySelector("header")!);
    expect(area(view).dataset.tier).toBe("saveFailure");
    expect(header().queryByRole("button", {name: "Retry save"})).toBeNull();
    expect(view.getByTestId("workbook-save-state").textContent).toBe("Save failed");
    await user.click(view.getByRole("button", {name: /^Show next message/}));
    expect(area(view).dataset.tier).toBe("warning");
    expect(view.getAllByRole("button", {name: "Retry save"})).toHaveLength(1);
    await user.click(header().getByRole("button", {name: "Retry save"}));
    expect(onRetrySave).toHaveBeenCalledTimes(1);
    view.rerender(element({persistenceState: "saving", onRetrySave, fileNotice: xlsxWarnings}));
    expect((header().getByRole("button", {name: "Retry save"}) as HTMLButtonElement).disabled).toBe(true);
    await user.click(view.getByRole("button", {name: /^Show next message/}));
    expect(area(view).dataset.tier).toBe("saveFailure");
    expect(header().queryByRole("button", {name: "Retry save"})).toBeNull();
    view.rerender(element({persistenceState: "saved", onRetrySave, fileNotice: xlsxWarnings}));
    expect(header().queryByRole("button", {name: "Retry save"})).toBeNull();
    expect(area(view).dataset.tier).toBe("warning");
  });

  it.each([
    ["import error", "delimited-text-import-error"],
    ["save-copy error", "save-copy"],
    ["operation error", "workbook-operation-error"],
    ["file warning", "workbook-file-warnings"],
    ["validation feedback", "workbook-validation-feedback"],
  ] as const)("returns focus to the grid after dismissing a %s, so typing starts an edit", async (_name, kind) => {
    const user = userEvent.setup();
    const props: Props = kind === "save-copy" ? {onSaveCopy: async () => {throw new Error("blocked");}}
      : kind === "workbook-operation-error" ? {onNewWorkbook: async () => {throw new Error("blocked");}}
      : kind === "workbook-file-warnings" ? {fileNotice: xlsxWarnings} : {};
    if (kind === "workbook-validation-feedback") await warnRule();
    const view = render(element(props));
    if (kind === "delimited-text-import-error") fireEvent.change(view.getByTestId("delimited-text-file-input"),
      {target: {files: [{name: "bad.csv", size: 13, type: "text/csv", text: async () => "\"unterminated"}]}});
    // Save a copy stays a command finder entry (File > Save as… replaced it in the menu).
    if (kind === "save-copy") await runFinderCommand(view.container, "file-save-copy");
    if (kind === "workbook-operation-error") runAppMenuCommand(view.container, "file-new-workbook");
    if (kind === "workbook-validation-feedback") await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "B"}]});});
    await waitFor(() => expect(view.queryByTestId("workbook-message-area")).not.toBeNull());
    const dismiss = within(area(view)).getByRole("button", {name: /^Dismiss/});
    dismiss.focus(); await user.keyboard("{Enter}");
    expect(view.queryByTestId("workbook-message-area")).toBeNull();
    expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
    await user.keyboard("x");
    await waitFor(() => expect(session.snapshot().editing?.input).toBe("x"));
  });

  it("queues the also-open-in-another-tab warning with the file warnings, ahead of the copy notice, until dismissed", async () => {
    vi.useFakeTimers({toFake: ["Date"]});
    const onDismiss = vi.fn(), otherTabWarning = {id: 1, onDismiss};
    const view = render(element({fileNotice: xlsxWarnings, otherTabWarning}));
    view.rerender(element({fileNotice: {fileName: "Budget (copy)", operation: "copy", diagnostics: []}, otherTabWarning}));
    const visible = () => [area(view).dataset.tier, view.getByTestId("workbook-message-area").querySelector("[data-testid]")!.getAttribute("data-testid")];
    const shown = [visible()];
    for (let index = 0; index < 2; index++) {fireEvent.click(view.getByRole("button", {name: /^Show next message/})); shown.push(visible());}
    expect(shown).toEqual([["warning", "workbook-other-tab-warning"], ["warning", "workbook-file-warnings"], ["info", "workbook-copy-made"]]);
    fireEvent.click(view.getByRole("button", {name: /^Show next message/}));
    const warning = view.getByTestId("workbook-other-tab-warning");
    expect(warning.getAttribute("role")).toBe("status"); expect(warning.dataset.tone).toBe("warning");
    expect(within(warning).getByTestId("workbook-message-text").textContent)
      .toBe("This workbook is open in another tab. Changes saved in one tab can make saving fail in the other. Close one tab to be safe.");
    fireEvent.click(within(warning).getByRole("button", {name: "Dismiss notification"}));
    expect(onDismiss).toHaveBeenCalledOnce();
    // The host clears the notice after a dismissal.
    view.rerender(element({fileNotice: {fileName: "Budget (copy)", operation: "copy", diagnostics: []}}));
    expect(view.queryByTestId("workbook-other-tab-warning")).toBeNull();
    expect(visible()).toEqual(["warning", "workbook-file-warnings"]);
  });

  it("words the also-open-in-another-tab warning in French", () => {
    const view = render(element({displayLanguage: "fr", otherTabWarning: {id: 1, onDismiss: () => {}}}));
    const warning = view.getByTestId("workbook-other-tab-warning");
    expect(within(warning).getByTestId("workbook-message-text").textContent)
      .toBe("Ce classeur est ouvert dans un autre onglet. Les modifications enregistrées dans un onglet peuvent empêcher l'enregistrement dans l'autre. Fermez un onglet par précaution.");
    expect(within(warning).getByRole("button", {name: "Fermer la notification"})).toBeTruthy();
  });

  it.each([
    {language: "en" as const, dismiss: "Dismiss notification",
      text: "A version of this workbook could not be kept in its version history (browser storage may be full). Your changes are saved."},
    {language: "fr" as const, dismiss: "Fermer la notification",
      text: "Une version de ce classeur n’a pas pu être conservée dans son historique des versions (le stockage du navigateur est peut-être plein). Vos modifications sont enregistrées."},
  ])("shows the version-history warning as a dismissible warning ($language)", ({language, dismiss, text}) => {
    const onDismiss = vi.fn();
    const view = render(element({displayLanguage: language, persistenceState: "saved", historyWarning: {id: 1, onDismiss}}));
    expect(area(view).dataset.tier).toBe("warning");
    const warning = view.getByTestId("workbook-history-warning");
    expect(warning.dataset.tone).toBe("warning"); expect(warning.getAttribute("role")).toBe("status");
    expect(within(warning).getByTestId("workbook-message-text").textContent).toBe(text);
    fireEvent.click(within(warning).getByRole("button", {name: dismiss}));
    expect(onDismiss).toHaveBeenCalledOnce();
    view.rerender(element({displayLanguage: language, persistenceState: "saved"}));
    expect(view.queryByTestId("workbook-history-warning")).toBeNull();
  });

  it("shows sheet operations as information notices queued behind a save failure, without replaying on mount", async () => {
    vi.useFakeTimers({shouldAdvanceTime: true});
    await session.createSheet("Before mount");
    const view = render(element({persistenceState: "saved"}));
    expect(view.queryByTestId("workbook-sheet-feedback")).toBeNull();
    await act(async () => {await session.createSheet("New");});
    expect(area(view).dataset.tier).toBe("info");
    expect(view.getByTestId("workbook-sheet-feedback").textContent).toBe("Sheet added");
    expect(view.getByTestId("workbook-sheet-feedback").getAttribute("role")).toBe("status");
    view.rerender(element({persistenceState: "error"}));
    await act(async () => {await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Data"});});
    expect(area(view).dataset.tier).toBe("saveFailure");
    expect(view.queryByTestId("workbook-sheet-feedback")).toBeNull();
    expect(view.getByRole("button", {name: /^Show next message/}).textContent).toBe("+1 more");
    // Information still times out while it waits.
    act(() => {vi.advanceTimersByTime(5_000);});
    expect(view.queryByRole("button", {name: /^Show next message/})).toBeNull();
    view.rerender(element({persistenceState: "saved"}));
    expect(view.queryByTestId("workbook-message-area")).toBeNull();
    // No separate toast exists.
    expect(document.querySelectorAll('[data-testid="workbook-sheet-feedback"]')).toHaveLength(0);
  });
});
