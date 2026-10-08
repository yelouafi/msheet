import {fireEvent, within} from "@testing-library/react";

/** Follow the visible overflow trigger before exercising advanced controls. */
export function toolbarTools(container: HTMLElement) {
  const toolbar = within(container).getByTestId("workbook-command-toolbar");
  const more = within(toolbar).getByTestId("workbook-command-toolbar-more");
  if (more.getAttribute("aria-expanded") !== "true") fireEvent.click(more);
  return within(toolbar);
}

export function contextSubmenu(menu: HTMLElement, label: string) {
  fireEvent.click(within(menu).getByRole("menuitem", {name: label}), {detail: 1});
  return within(document.body).getByRole("menu", {name: label});
}
