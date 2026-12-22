// @vitest-environment jsdom
import {cleanup, fireEvent, render, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {AppMenuBarContent} from "../AppMenuBarContent";
import {getUiStrings} from "../ui-messages";
afterEach(cleanup);

it("reports its menus closed when it unmounts with one open (Hide menus)", () => {
  const onOpenChange = vi.fn(), {t} = getUiStrings("en");
  const commands = [{id: "view-menus", label: "Menus", enabled: true, checked: true, run: () => {}}];
  const view = render(<AppMenuBarContent commands={commands} t={t} onOpenChange={onOpenChange} />);
  fireEvent.click(within(view.container).getByRole("menuitem", {name: "View"}));
  expect(onOpenChange.mock.calls.at(-1)).toEqual([true]);
  onOpenChange.mockClear();
  view.unmount();
  expect(onOpenChange.mock.calls).toEqual([[false]]);
});
