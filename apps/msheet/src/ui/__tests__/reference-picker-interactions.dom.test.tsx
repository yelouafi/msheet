// @vitest-environment jsdom
import {cleanup, fireEvent, render, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {useReferencePickerInteractions} from "../use-reference-picker-interactions";
afterEach(cleanup);

it("lets an active picker consume Escape before the focused grid handles it", () => {
  const cancel = vi.fn(), gridKey = vi.fn();
  function Host({active}: {active: boolean}) {
    useReferencePickerInteractions({active, onCancel: cancel});
    return <div role="grid" tabIndex={0} onKeyDown={event => {gridKey(event.key); event.preventDefault(); event.stopPropagation();}} />;
  }
  const {container, rerender} = render(<Host active />), grid = within(container).getByRole("grid");
  grid.focus();
  fireEvent.keyDown(grid, {key: "Escape"});
  expect(cancel).toHaveBeenCalledTimes(1); expect(gridKey).not.toHaveBeenCalled();
  fireEvent.keyDown(grid, {key: "ArrowDown"});
  expect(gridKey).toHaveBeenCalledWith("ArrowDown"); expect(cancel).toHaveBeenCalledTimes(1);
  rerender(<Host active={false} />);
  fireEvent.keyDown(grid, {key: "Escape"});
  expect(gridKey).toHaveBeenCalledWith("Escape"); expect(cancel).toHaveBeenCalledTimes(1);
});
