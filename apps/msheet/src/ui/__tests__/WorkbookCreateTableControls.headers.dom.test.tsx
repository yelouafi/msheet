// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {CreateTableLauncher as WorkbookCreateTableControls} from "./popover-test-host";
afterEach(cleanup);

it.each([
  ["text over numbers", "Name\tAmount\nA\t2\nB\t3", true],
  ["a mixed first row", "Name\t2026\nA\t2\nB\t3", false],
])("defaults the headers checkbox from the session guess for %s and creates the table with it", async (_shape, tsv, hasHeaders) => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText(tsv); session.goTo("A1");
  const view = render(<WorkbookCreateTableControls session={session} displayLanguage="en" onError={() => {}} returnFocusToGrid={() => {}} />);
  try {
    fireEvent.click(view.getByRole("button", {name: "Create table"}));
    expect((view.getByRole("checkbox", {name: "My table has headers"}) as HTMLInputElement).checked).toBe(hasHeaders);
    fireEvent.submit(view.getByRole("dialog"));
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
    const tables = Object.values(session.snapshot().workbook.tables);
    expect(tables).toHaveLength(1);
    expect(tables[0].hasHeaders).toBe(hasHeaders);
  } finally {view.unmount(); session.dispose();}
});
