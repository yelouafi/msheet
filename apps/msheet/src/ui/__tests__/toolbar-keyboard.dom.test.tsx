// @vitest-environment jsdom
import {cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {handleToolbarKeyDown} from "../toolbar-keyboard";
afterEach(cleanup);
it("wraps visible toolbar controls and skips hidden, disabled and popup controls", () => {
  const view = render(<div role="toolbar" onKeyDown={handleToolbarKeyDown}>
    <button>First</button><button disabled>Disabled</button><div hidden><button>Hidden</button></div>
    <div style={{display: "none"}}><button>CSS hidden</button></div>
    <div><button aria-haspopup="dialog">Options</button><div role="dialog" hidden><button>Closed popover</button></div></div>
    <div role="dialog" aria-label="Open popover"><button>Popover command</button></div>
    <div role="menu"><button>Menu command</button></div>
    <button>Last</button>
  </div>);
  const first = view.getByText("First"), trigger = view.getByText("Options"), last = view.getByText("Last");
  first.focus(); fireEvent.keyDown(first, {key: "ArrowRight"}); expect(document.activeElement).toBe(trigger);
  fireEvent.keyDown(trigger, {key: "ArrowRight"}); expect(document.activeElement).toBe(last);
  fireEvent.keyDown(last, {key: "ArrowRight"}); expect(document.activeElement).toBe(first);
  fireEvent.keyDown(first, {key: "ArrowLeft"}); expect(document.activeElement).toBe(last);
  fireEvent.keyDown(last, {key: "Home"}); expect(document.activeElement).toBe(first);
  fireEvent.keyDown(first, {key: "End"}); expect(document.activeElement).toBe(last);
});
it("leaves input, slider, select, editable, popup and modified keys untouched", () => {
  const view = render(<div role="toolbar" onKeyDown={handleToolbarKeyDown}>
    <button>First</button><input aria-label="Text" /><input aria-label="Zoom" type="range" />
    <select aria-label="Choice"><option>One</option></select><div contentEditable tabIndex={0}>Editable</div>
    <div role="dialog"><button>Dialog command</button></div><div role="menu"><button>Menu command</button></div>
    <button onKeyDown={event => event.preventDefault()}>Handled</button>
  </div>);
  for (const element of [view.getByLabelText("Text"), view.getByLabelText("Zoom"), view.getByLabelText("Choice"),
    view.getByText("Editable"), view.getByText("Dialog command"), view.getByText("Menu command"), view.getByText("Handled")]) {
    element.focus(); fireEvent.keyDown(element, {key: "ArrowRight"}); expect(document.activeElement).toBe(element);
  }
  const first = view.getByText("First"); first.focus(); fireEvent.keyDown(first, {key: "End", ctrlKey: true}); expect(document.activeElement).toBe(first);
});
