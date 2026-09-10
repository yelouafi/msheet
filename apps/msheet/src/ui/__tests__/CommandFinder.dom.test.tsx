// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {CommandFinder, type CommandFinderItem} from "../CommandFinder";

afterEach(() => {cleanup(); vi.restoreAllMocks();});
const commands: CommandFinderItem[] = [
  {id: "undo", label: "Undo", categoryLabel: "Edit", enabled: false, shortcut: "Ctrl+Z"},
  {id: "split", label: "Split vertically", categoryLabel: "View", keywords: "panes", enabled: true},
  {id: "print", label: "Print settings", categoryLabel: "File", enabled: true},
];

it("searches plain localized entries and emits only enabled command IDs", async () => {
  const events: string[] = [];
  const view = render(<CommandFinder open commands={commands} displayLanguage="en" onClose={() => events.push("close")} onExecute={id => events.push(id)} />);
  const input = view.getByRole("combobox");
  await waitFor(() => expect(document.activeElement).toBe(input));
  fireEvent.keyDown(input, {key: "Enter"}); expect(events).toEqual([]);
  fireEvent.change(input, {target: {value: " PANES "}});
  expect(view.getAllByRole("option")).toHaveLength(1);
  const option = view.getByRole("option");
  expect(input.getAttribute("aria-activedescendant")).toBe(option.id);
  fireEvent.keyDown(input, {key: "Enter"}); expect(events).toEqual(["close", "split"]);
});

it("handles an empty result list and composition without closing or dispatching", () => {
  const close = vi.fn(), execute = vi.fn();
  const view = render(<CommandFinder open commands={commands} onClose={close} onExecute={execute} />);
  const input = view.getByRole("combobox");
  fireEvent.change(input, {target: {value: "missing"}});
  for (const key of ["ArrowDown", "ArrowUp", "Enter"]) fireEvent.keyDown(input, {key});
  expect(input.hasAttribute("aria-activedescendant")).toBe(false);
  expect(execute).not.toHaveBeenCalled();
  fireEvent.change(input, {target: {value: "print"}});
  fireEvent.keyDown(input, {key: "Enter", isComposing: true});
  fireEvent.keyDown(input, {key: "Escape", isComposing: true});
  expect(execute).not.toHaveBeenCalled(); expect(close).not.toHaveBeenCalled();
  fireEvent.keyDown(input, {key: "Enter"}); expect(execute).toHaveBeenCalledWith("print");
});

it("traps modal focus and rechecks availability when the supplied catalog changes", () => {
  const close = vi.fn(), execute = vi.fn();
  const view = render(<CommandFinder open commands={commands} onClose={close} onExecute={execute} />);
  const input = view.getByRole("combobox"), options = view.getAllByRole("option");
  input.focus(); fireEvent.keyDown(input, {key: "Tab", shiftKey: true});
  expect(document.activeElement).toBe(options[2]);
  fireEvent.keyDown(options[2], {key: "Tab"}); expect(document.activeElement).toBe(input);
  fireEvent.change(input, {target: {value: "print"}});
  view.rerender(<CommandFinder open commands={commands.map(command => ({...command, enabled: false}))} onClose={close} onExecute={execute} />);
  fireEvent.keyDown(input, {key: "Enter"}); expect(execute).not.toHaveBeenCalled();
  fireEvent.keyDown(input, {key: "Escape"}); expect(close).toHaveBeenCalledTimes(1);
});

it("limits visible results, searches later entries, and resets the query when reopened", () => {
  const catalog = Array.from({length: 20}, (_, index) => ({id: String(index), label: `Command ${index}`, categoryLabel: "Tools", enabled: true}));
  const props = {commands: catalog, displayLanguage: "fr" as const, onClose: vi.fn(), onExecute: vi.fn()};
  const view = render(<CommandFinder {...props} open />);
  expect(view.getAllByRole("option")).toHaveLength(12);
  const input = view.getByRole("combobox") as HTMLInputElement;
  fireEvent.change(input, {target: {value: "Command 19"}}); expect(view.getAllByRole("option")).toHaveLength(1);
  fireEvent.keyDown(input, {key: "Enter"}); expect(props.onExecute).toHaveBeenCalledWith("19");
  view.rerender(<CommandFinder {...props} open={false} />); expect(view.queryByRole("dialog")).toBeNull();
  view.rerender(<CommandFinder {...props} open />);
  expect((view.getByRole("combobox") as HTMLInputElement).value).toBe("");
  expect(view.getAllByRole("option")).toHaveLength(12);
});
