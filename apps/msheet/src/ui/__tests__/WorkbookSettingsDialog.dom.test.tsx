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
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  expect(session.snapshot().workbook.settings.locale).toBe("fr-FR");
  expect(session.snapshot().workbook.settings.functionLanguage).toBe("fr");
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
  fireEvent.click(view.getByRole("button", {name: t("settings.apply")}));
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Settings rejected"));
  expect(close).not.toHaveBeenCalled(); expect(language).not.toHaveBeenCalled();
  view.unmount(); session.dispose();
});
