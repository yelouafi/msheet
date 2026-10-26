// @vitest-environment jsdom
import {cleanup, render, waitFor} from "@testing-library/react";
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
