// @vitest-environment jsdom
import {act, cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookBorderStylePopover} from "../WorkbookBorderStyleControls";
import {TriggeredPopover} from "./popover-test-host";
afterEach(cleanup);
it("changes future border style without rewriting committed edges or history", async () => {
  const session = createWorkbookSession({}, () => {}); await session.applyBorderPreset("outer");
  const before = session.snapshot();
  const view = render(<TriggeredPopover testId="workbook-border-style-controls" label="Border options">{props =>
    <WorkbookBorderStylePopover session={session} displayLanguage={"en"} onError={() => {}} onReturnFocus={() => {}} {...props} />}</TriggeredPopover>);
  fireEvent.click(view.getByRole("button", {name: "Border options"}));
  fireEvent.change(view.getByRole("combobox", {name: "Border Thickness"}), {target: {value: "double"}});
  const color = view.getByRole("textbox", {name: "Border Color"});
  fireEvent.change(color, {target: {value: "#f00"}}); fireEvent.click(view.getByRole("button", {name: "Apply"}));
  expect(session.snapshot().borderStyle).toEqual({color: "#ff0000", width: 3, lineStyle: "double"});
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  fireEvent.change(color, {target: {value: "invalid-color"}}); fireEvent.click(view.getByRole("button", {name: "Apply"}));
  expect(color.getAttribute("aria-invalid")).toBe("true"); expect(session.snapshot().borderStyle.color).toBe("#ff0000");
  await act(async () => {session.goTo("B1"); await session.applyBorderPreset("outer");});
  expect(JSON.stringify(session.snapshot().workbook.sheet("sheet-1").borderEdges)).toContain('"lineStyle":"double"');
  view.unmount(); session.dispose();
});
