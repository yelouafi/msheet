// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import type {KeyInput} from "@msheet/interaction";
import {CommitFieldScopeProvider, createCommitFieldScope, useCommitField} from "../kit/use-commit-field";
import {getPanelHistoryCommand} from "../panel-history-shortcuts";

afterEach(cleanup);
const key = (input: Partial<KeyInput> & {key: string}): KeyInput => ({ctrl: false, meta: false, shift: false, alt: false, ...input});

function Panel() {
  const field = useCommitField({value: "Title", format: text => text, parse: text => ({ok: true, value: text}), commit: () => true, failureMessage: "x"});
  return <div data-testid="panel">
    <select data-testid="select"><option>a</option></select>
    <input type="checkbox" data-testid="checkbox" /><input type="radio" data-testid="radio" /><input type="range" data-testid="range" />
    <button type="button" data-testid="button">b</button>
    <input data-testid="commit-field" {...field.inputProps} />
    <input data-testid="plain-text" /><textarea data-testid="textarea" />
    <div data-testid="div" tabIndex={0} />
  </div>;
}

function setup() {
  const scope = createCommitFieldScope();
  const view = render(<><CommitFieldScopeProvider value={scope}><Panel /></CommitFieldScopeProvider><select data-testid="outside" /></>);
  const panel = view.getByTestId("panel");
  const command = (testId: string, input: KeyInput = key({key: "z", ctrl: true})) => getPanelHistoryCommand(input, view.getByTestId(testId), panel, scope);
  return {view, command};
}

it("runs workbook undo from non-text panel controls", () => {
  const {command} = setup();
  expect(["select", "checkbox", "radio", "range", "button"].map(testId => command(testId))).toEqual(["undo", "undo", "undo", "undo", "undo"]);
});

it("uses the grid's undo and redo chords: Ctrl or Cmd, Y and Shift+Z", () => {
  const {command} = setup();
  expect([
    command("select", key({key: "z", meta: true})),
    command("select", key({key: "y", ctrl: true})),
    command("select", key({key: "Z", ctrl: true, shift: true})),
    command("select", key({key: "y", meta: true})),
    command("select", key({key: "z"})),
    command("select", key({key: "z", ctrl: true, alt: true})),
    command("select", key({key: "b", ctrl: true})),
    command("select", key({key: "z", ctrl: true, composing: true})),
  ]).toEqual(["undo", "redo", "redo", "redo", null, null, null, null]);
});

it("runs it from a commit field only while the field holds no draft; other text fields keep native undo", () => {
  const {view, command} = setup();
  expect(command("commit-field")).toBe("undo");
  fireEvent.change(view.getByTestId("commit-field"), {target: {value: "Typed"}});
  expect(command("commit-field")).toBeNull();
  fireEvent.keyDown(view.getByTestId("commit-field"), {key: "Enter"});
  expect(command("commit-field")).toBe("undo");
  expect([command("plain-text"), command("textarea"), command("div")]).toEqual([null, null, null]);
});

it("ignores keys from outside the panel (portaled popovers, modals, cards)", () => {
  const {command} = setup();
  expect(command("outside")).toBeNull();
});
