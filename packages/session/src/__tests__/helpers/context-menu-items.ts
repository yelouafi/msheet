import type {WorkbookContextMenuItem} from "../../workbook-context-menu";

/** The context-menu item with this id, whichever section groups it; throws when absent. */
export function contextMenuItem(model: {readonly sections: readonly {readonly items: readonly WorkbookContextMenuItem[]}[]}, id: string): WorkbookContextMenuItem {
  const matches = model.sections.flatMap(section => section.items).filter(item => item.id === id);
  if (matches.length !== 1) throw new Error(`Expected one context menu item ${id}, found ${matches.length}`);
  return matches[0];
}

/** The context-menu items with these ids, in the given order; throws when any is absent. */
export function contextMenuItems(model: Parameters<typeof contextMenuItem>[0], ids: readonly string[]): WorkbookContextMenuItem[] {
  return ids.map(id => contextMenuItem(model, id));
}
