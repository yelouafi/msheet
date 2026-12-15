// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Settings must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookSettingsDialog} from "../WorkbookSettingsDialog";
import {getUiStrings} from "../ui-messages";
import {loadPersistedUiSettings, savePersistedDefaultWorkbookSettings} from "../../store/display-language-persistence";
afterEach(() => {cleanup(); localStorage.clear();});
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

const STORAGE_KEY = "msheet-ui-settings";
const BROWSER_DEFAULT = {locale: "en-US", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: "", thousandsSeparator: "", currencySymbol: ""};
const saveAsDefaultBox = (view: ReturnType<typeof render>) => view.getByRole("checkbox", {name: t("settings.saveRegionalDefault")}) as HTMLInputElement;
const storedDefault = () => JSON.parse(localStorage.getItem(STORAGE_KEY) ?? "{}").defaultWorkbookSettings;

it("opens with the save-as-default box unchecked every time, even after it was checked", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const open = () => render(<WorkbookSettingsDialog session={session} displayLanguage="en" onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings} onDisplayLanguageChange={() => {}} onClose={() => {}} returnFocusToGrid={() => {}} onError={() => {}} />);
  const first = open();
  expect(saveAsDefaultBox(first).checked).toBe(false);
  fireEvent.click(saveAsDefaultBox(first));
  expect(saveAsDefaultBox(first).checked).toBe(true);
  fireEvent.click(first.getByRole("button", {name: t("settings.cancel")}));
  first.unmount();
  const second = open();
  expect(saveAsDefaultBox(second).checked).toBe(false);
  second.unmount();
  expect(localStorage.getItem(STORAGE_KEY)).toBeNull();
  session.dispose();
});

it("saves the committed regional settings as the default without the name, and undo/redo leave it alone", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn(), language = vi.fn();
  expect((await session.execute({kind: "workbook.setSettings", settings: {workbookName: "Budget"}})).status).toBe("committed");
  const view = render(<WorkbookSettingsDialog session={session} displayLanguage="en" onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings} onDisplayLanguageChange={language} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByLabelText(t("settings.locale")), {target: {value: "fr-FR"}});
  fireEvent.change(view.getByLabelText(t("settings.decimalSeparator")), {target: {value: ","}});
  fireEvent.change(view.getByLabelText(t("settings.thousandsSeparator")), {target: {value: "."}});
  fireEvent.click(saveAsDefaultBox(view));
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  const saved = {locale: "fr-FR", functionLanguage: "", dateOrderPreference: "browser", decimalSeparator: ",", thousandsSeparator: ".", currencySymbol: ""};
  expect(session.snapshot().workbook.settings).toEqual({...saved, workbookName: "Budget"});
  expect(storedDefault()).toEqual(saved);
  expect(loadPersistedUiSettings().defaultWorkbookSettings).toEqual(saved);
  expect(language).toHaveBeenCalledWith("en");
  // One entry for the name, one for the settings: the default adds none.
  expect(session.snapshot().history).toEqual({undoDepth: 2, redoDepth: 0});
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.settings).toEqual({...BROWSER_DEFAULT, workbookName: "Budget"});
  expect(storedDefault()).toEqual(saved);
  await act(async () => {await session.redo();});
  expect(session.snapshot().workbook.settings).toEqual({...saved, workbookName: "Budget"});
  expect(storedDefault()).toEqual(saved);
  view.unmount(); session.dispose();
});

it("saves the default from the workbook as published after the commit, not from the draft", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn();
  // Another change lands before the dialog reads the result; the default follows the workbook.
  const later = {...session, execute: async (command: Parameters<typeof session.execute>[0]) => {
    const result = await session.execute(command);
    await session.execute({kind: "workbook.setSettings", settings: {currencySymbol: "CHF"}});
    return result;
  }};
  const view = render(<WorkbookSettingsDialog session={later} displayLanguage="en" onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings} onDisplayLanguageChange={() => {}} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByLabelText(t("settings.locale")), {target: {value: "fr-FR"}});
  fireEvent.click(saveAsDefaultBox(view));
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  expect(storedDefault()).toEqual({...BROWSER_DEFAULT, locale: "fr-FR", currencySymbol: "CHF"});
  view.unmount(); session.dispose();
});

it("saves the current workbook settings as the default when nothing changed, adding no history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn(), language = vi.fn();
  expect((await session.execute({kind: "workbook.setSettings", settings: {locale: "de-de", dateOrderPreference: "dmy", currencySymbol: "€", workbookName: "Budget"}})).status).toBe("committed");
  const view = render(<WorkbookSettingsDialog session={session} displayLanguage="en" onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings} onDisplayLanguageChange={language} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  // Published while the dialog is open: the default comes from the workbook, not the draft taken at open.
  expect((await session.execute({kind: "workbook.setSettings", settings: {functionLanguage: "fr"}})).status).toBe("committed");
  const before = session.snapshot();
  fireEvent.click(saveAsDefaultBox(view));
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  expect(close).toHaveBeenCalledTimes(1); expect(language).toHaveBeenCalledWith("en");
  expect(storedDefault()).toEqual({locale: "de-DE", functionLanguage: "fr", dateOrderPreference: "dmy", decimalSeparator: "", thousandsSeparator: "", currencySymbol: "€"});
  expect(session.snapshot()).toBe(before);
  expect(session.snapshot().history).toEqual({undoDepth: 2, redoDepth: 0});
  view.unmount(); session.dispose();
});

it("does not save the default when the settings are rejected", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn(), language = vi.fn();
  const before = session.snapshot();
  const view = render(<WorkbookSettingsDialog session={session} displayLanguage="en" onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings} onDisplayLanguageChange={language} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByLabelText(t("settings.locale")), {target: {value: "fr-FR"}});
  fireEvent.change(view.getByLabelText(t("settings.decimalSeparator")), {target: {value: ","}});
  fireEvent.change(view.getByLabelText(t("settings.thousandsSeparator")), {target: {value: ","}});
  fireEvent.click(saveAsDefaultBox(view));
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Numeric separators must differ."));
  expect(close).not.toHaveBeenCalled(); expect(language).not.toHaveBeenCalled();
  expect(session.snapshot().workbook.settings).toEqual(before.workbook.settings);
  expect(localStorage.getItem(STORAGE_KEY)).toBeNull();
  expect(loadPersistedUiSettings().defaultWorkbookSettings).toEqual(BROWSER_DEFAULT);
  view.unmount(); session.dispose();
});

it("leaves the stored default untouched when the box is not checked", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn();
  const stored = {...BROWSER_DEFAULT, locale: "fr-FR", currencySymbol: "€"};
  localStorage.setItem(STORAGE_KEY, JSON.stringify({defaultWorkbookSettings: stored}));
  const view = render(<WorkbookSettingsDialog session={session} displayLanguage="en" onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings} onDisplayLanguageChange={() => {}} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  fireEvent.change(view.getByLabelText(t("settings.dateOrder")), {target: {value: "ymd"}});
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  expect(session.snapshot().workbook.settings.dateOrderPreference).toBe("ymd");
  expect(storedDefault()).toEqual(stored);
  view.unmount();
  const unchanged = render(<WorkbookSettingsDialog session={session} displayLanguage="en" onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings} onDisplayLanguageChange={() => {}} onClose={close} returnFocusToGrid={() => {}} onError={() => {}} />);
  fireEvent.click(unchanged.getByRole("button", {name: t("settings.apply")}));
  expect(close).toHaveBeenCalledTimes(2);
  expect(storedDefault()).toEqual(stored);
  unchanged.unmount(); session.dispose();
});

it("offers no save-as-default choice when the host cannot store one", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const view = render(<WorkbookSettingsDialog session={session} displayLanguage="en" onDisplayLanguageChange={() => {}} onClose={() => {}} returnFocusToGrid={() => {}} onError={() => {}} />);
  expect(view.queryAllByRole("checkbox")).toHaveLength(0);
  view.unmount(); session.dispose();
});
