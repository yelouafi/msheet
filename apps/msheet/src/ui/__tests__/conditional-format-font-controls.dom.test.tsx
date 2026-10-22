// @vitest-environment jsdom
import {act, cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {ConditionalFontFamilyPicker} from "../conditional-format-font-controls";

afterEach(() => {cleanup(); vi.restoreAllMocks();});

it("matches font-family typeahead against the font name, not the option's accessible-name prefix", () => {
  vi.spyOn(Date, "now").mockReturnValue(1_000);
  const view = render(<ConditionalFontFamilyPicker value={undefined} onChange={() => {}} />);
  const trigger = view.getByRole("button", {name: "Font family: Default"});
  act(() => trigger.focus()); fireEvent.click(trigger);
  expect(document.activeElement).toBe(view.getByRole("menuitemradio", {name: "Font family option: Default"}));
  fireEvent.keyDown(document.activeElement!, {key: "a"});
  fireEvent.keyDown(document.activeElement!, {key: "r"});
  expect(document.activeElement).toBe(view.getByRole("menuitemradio", {name: "Font family option: Arial"}));
});
