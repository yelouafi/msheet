// @vitest-environment jsdom
import {fireEvent, cleanup, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookHyperlinkDialog} from "../WorkbookHyperlinkDialog";
afterEach(cleanup);

it("opens on the address field, where the link is typed, rather than on the target type", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    const view = render(<WorkbookHyperlinkDialog session={session} displayLanguage="en" onClose={() => {}} returnFocusToGrid={() => {}} />);
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("hyperlink-target")));
    expect((view.getByTestId("hyperlink-target-kind") as HTMLSelectElement).value).toBe("url");
  } finally {session.dispose();}
});

it("retains the whole hyperlink range draft with its localized rejection", async () => {
  const session = createWorkbookSession({rows: 10, cols: 30}, error => {throw error;});
  const view = render(<WorkbookHyperlinkDialog session={session} displayLanguage="fr" onClose={() => {}} returnFocusToGrid={() => {}} />);
  try {
    const before = session.snapshot().workbook.document();
    fireEvent.change(view.getByTestId("hyperlink-target-kind"), {target: {value: "range"}});
    const input = view.getByTestId("hyperlink-target") as HTMLInputElement;
    fireEvent.change(input, {target: {value: "C:C"}});
    await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Les lignes ou colonnes entières ne sont pas encore prises en charge ici."));
    fireEvent.keyDown(input, {key: "Enter"});
    expect(input.value).toBe("C:C");
    expect((view.getByTestId("hyperlink-save") as HTMLButtonElement).disabled).toBe(true);
    expect(view.getByRole("dialog")).toBeTruthy();
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.hyperlink).toBeUndefined();
  } finally {view.unmount(); session.dispose();}
});
