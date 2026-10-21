// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Settings must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookSettingsDialog} from "../WorkbookSettingsDialog";
import {getUiStrings} from "../ui-messages";
afterEach(cleanup);
const {t} = getUiStrings("en");
it("commits workbook settings separately from the browser language and supports exact undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), before = session.snapshot();
  const close = vi.fn(), language = vi.fn(), focus = vi.fn();
  const view = render(<WorkbookSettingsDialog session={session} displayLanguage="en" onDisplayLanguageChange={language} onClose={close} returnFocusToGrid={focus} onError={() => {}} />);
  fireEvent.change(view.getByLabelText(t("settings.locale")), {target: {value: "fr-FR"}});
  fireEvent.change(view.getByLabelText(t("settings.functionLanguage")), {target: {value: "fr"}});
  fireEvent.change(view.getByLabelText(t("settings.dateOrder")), {target: {value: "ymd"}});
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  expect(session.snapshot().workbook.settings.locale).toBe("fr-FR");
  expect(session.snapshot().workbook.settings.functionLanguage).toBe("fr");
  expect(session.snapshot().workbook.settings.dateOrderPreference).toBe("ymd");
  expect(session.snapshot().workbook.settings).not.toHaveProperty("displayLanguage");
  expect(language).toHaveBeenCalledWith("en"); expect(focus).toHaveBeenCalledTimes(1);
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.settings).toEqual(before.workbook.settings);
  view.unmount(); session.dispose();
});
it("keeps rejected drafts open and never applies the browser preference on failure", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn(), language = vi.fn();
  const rejectingSession = {...session, execute: vi.fn().mockResolvedValue({status: "rejected", code: "invalidCommand", message: "Settings rejected"})};
  const view = render(<WorkbookSettingsDialog session={rejectingSession} displayLanguage="en" onDisplayLanguageChange={language} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByLabelText(t("settings.locale")), {target: {value: "fr-FR"}});
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Settings rejected"));
  expect(close).not.toHaveBeenCalled(); expect(language).not.toHaveBeenCalled();
  view.unmount(); session.dispose();
});

it("dismisses at once on Cancel while a save is pending and ignores the save when it settles", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn(), language = vi.fn(), focus = vi.fn();
  let settle!: () => void;
  const held = {...session, execute: (command: Parameters<typeof session.execute>[0]) =>
    new Promise<void>(resolve => {settle = resolve;}).then(() => session.execute(command))};
  const view = render(<WorkbookSettingsDialog session={held} displayLanguage="en" onDisplayLanguageChange={language} onClose={close} returnFocusToGrid={focus} onError={() => {}} />);
  try {
    fireEvent.change(view.getByLabelText(t("settings.locale")), {target: {value: "fr-FR"}});
    fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
    expect((view.getByRole("button", {name: t("settings.apply")}) as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(view.getByRole("button", {name: t("settings.cancel")}));
    expect(close).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(focus).toHaveBeenCalledTimes(1));
    await act(async () => {settle();});
    await waitFor(() => expect(session.snapshot().workbook.settings.locale).toBe("fr-FR"));
    expect(language).not.toHaveBeenCalled();
    expect(close).toHaveBeenCalledTimes(1); expect(focus).toHaveBeenCalledTimes(1);
  } finally {view.unmount(); session.dispose();}
});

it("changes only the display language without disturbing a rejected edit or workbook state", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}});
  session.beginEdit("invalid"); expect((await session.commitEdit())?.status).toBe("rejected");
  const before = session.snapshot(), execute = vi.fn(session.execute), language = vi.fn(), close = vi.fn();
  const view = render(<WorkbookSettingsDialog session={{...session, execute}} displayLanguage="en" onDisplayLanguageChange={language} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByLabelText(t("settings.displayLanguage")), {target: {value: "fr"}});
  fireEvent.click(view.getByRole("button", {name: getUiStrings("fr").t("settings.apply")}));
  expect(language).toHaveBeenCalledWith("fr"); expect(close).toHaveBeenCalledOnce(); expect(execute).not.toHaveBeenCalled(); expect(session.snapshot()).toBe(before);
  view.unmount(); session.dispose();
});
