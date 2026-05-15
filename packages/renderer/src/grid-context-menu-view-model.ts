export const GRID_CONTEXT_MENU_WIDTH = 256;
export const GRID_CONTEXT_MENU_PASTE_SPECIAL_SUBMENU_WIDTH = 172;
export const GRID_CONTEXT_MENU_TABLE_SUBMENU_WIDTH = 244;

const GRID_CONTEXT_MENU_VIEWPORT_PADDING = 8;
const DEFAULT_CONTEXT_MENU_HEIGHT = 240;
const GRID_CONTEXT_MENU_ROOT_PADDING = 4;
const GRID_CONTEXT_MENU_ITEM_HEIGHT = 32;
const GRID_CONTEXT_MENU_SEPARATOR_HEIGHT = 9;
const GRID_CONTEXT_MENU_SUBMENU_HORIZONTAL_OVERLAP = 6;
const GRID_CONTEXT_MENU_SUBMENU_VERTICAL_OFFSET = 4;

export interface GridContextMenuPlacementState<TContextMenuKind> {
  kind: TContextMenuKind;
  x: number;
  y: number;
}

export interface GridContextMenuViewportSize {
  height: number;
  width: number;
}

export interface GridContextMenuRootRect {
  left: number;
  top: number;
  width: number;
}

export type GridContextMenuSubmenuKind = "pasteSpecial" | "tableStructural";

export interface GridContextMenuSubmenuRect {
  left: number;
  top: number;
  width: number;
}

export interface GridContextMenuSubmenuViewModels {
  pasteSpecial: GridContextMenuSubmenuRect | null;
  tableStructural: GridContextMenuSubmenuRect | null;
}

export interface GridContextMenuViewModel<TContextMenuKind, TContextMenuModel> {
  model: TContextMenuModel;
  rootRect: GridContextMenuRootRect;
  state: GridContextMenuPlacementState<TContextMenuKind>;
  submenus: GridContextMenuSubmenuViewModels;
}

export interface CreateGridContextMenuViewModelInput<
  TContextMenuKind,
  TContextMenuModel,
> {
  menuHeight?: number;
  menuWidth?: number;
  model: TContextMenuModel | null;
  state: GridContextMenuPlacementState<TContextMenuKind> | null;
  viewportSize: GridContextMenuViewportSize;
}

export function createGridContextMenuViewModel<
  TContextMenuKind,
  TContextMenuModel,
>({
  menuHeight = DEFAULT_CONTEXT_MENU_HEIGHT,
  menuWidth = GRID_CONTEXT_MENU_WIDTH,
  model,
  state,
  viewportSize,
}: CreateGridContextMenuViewModelInput<
  TContextMenuKind,
  TContextMenuModel
>): GridContextMenuViewModel<TContextMenuKind, TContextMenuModel> | null {
  if (!model || !state) return null;
  const rootRect = getGridContextMenuRootRect({
    menuHeight,
    menuWidth,
    viewportHeight: viewportSize.height,
    viewportWidth: viewportSize.width,
    x: state.x,
    y: state.y,
  });

  return {
    model,
    rootRect,
    state,
    submenus: createGridContextMenuSubmenuViewModels({
      model,
      rootRect,
      viewportSize,
    }),
  };
}

function getGridContextMenuRootRect({
  menuHeight,
  menuWidth,
  viewportHeight,
  viewportWidth,
  x,
  y,
}: {
  menuHeight: number;
  menuWidth: number;
  viewportHeight: number;
  viewportWidth: number;
  x: number;
  y: number;
}): GridContextMenuRootRect {
  return {
    left: Math.min(
      viewportWidth - menuWidth - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
      Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, x),
    ),
    top: Math.min(
      viewportHeight - menuHeight - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
      Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, y),
    ),
    width: menuWidth,
  };
}

function createGridContextMenuSubmenuViewModels({
  model,
  rootRect,
  viewportSize,
}: {
  model: unknown;
  rootRect: GridContextMenuRootRect;
  viewportSize: GridContextMenuViewportSize;
}): GridContextMenuSubmenuViewModels {
  const submenus: GridContextMenuSubmenuViewModels = {
    pasteSpecial: null,
    tableStructural: null,
  };
  const sections = getGridContextMenuSections(model);
  let offsetTop = GRID_CONTEXT_MENU_ROOT_PADDING;

  sections.forEach((section, sectionIndex) => {
    if (sectionIndex > 0) {
      offsetTop += GRID_CONTEXT_MENU_SEPARATOR_HEIGHT;
    }

    const result = layoutGridContextMenuSection({
      offsetTop,
      rootRect,
      section,
      submenus,
      viewportSize,
    });

    offsetTop = result.offsetTop;
  });

  return submenus;
}

function layoutGridContextMenuSection({
  offsetTop,
  rootRect,
  section,
  submenus,
  viewportSize,
}: {
  offsetTop: number;
  rootRect: GridContextMenuRootRect;
  section: GridContextMenuSectionSource;
  submenus: GridContextMenuSubmenuViewModels;
  viewportSize: GridContextMenuViewportSize;
}): { offsetTop: number } {
  switch (section.kind) {
    case "clipboard":
      return layoutGridContextMenuClipboardSection({
        offsetTop,
        rootRect,
        section,
        submenus,
        viewportSize,
      });
    case "rowStructural":
    case "columnStructural":
      return layoutGridContextMenuStructuralSection({
        offsetTop,
        rootRect,
        section,
        submenus,
        viewportSize,
      });
    default:
      return {
        offsetTop: offsetTop + section.items.length * GRID_CONTEXT_MENU_ITEM_HEIGHT,
      };
  }
}

function layoutGridContextMenuClipboardSection({
  offsetTop,
  rootRect,
  section,
  submenus,
  viewportSize,
}: {
  offsetTop: number;
  rootRect: GridContextMenuRootRect;
  section: GridContextMenuSectionSource;
  submenus: GridContextMenuSubmenuViewModels;
  viewportSize: GridContextMenuViewportSize;
}): { offsetTop: number } {
  let nextOffsetTop = offsetTop;

  section.items.forEach((item) => {
    if (item.kind === "pasteSpecial") {
      nextOffsetTop += GRID_CONTEXT_MENU_SEPARATOR_HEIGHT;
      submenus.pasteSpecial = createGridContextMenuSubmenuRect({
        rootRect,
        submenuHeight: getGridContextMenuPasteSpecialSubmenuHeight(item),
        submenuWidth: GRID_CONTEXT_MENU_PASTE_SPECIAL_SUBMENU_WIDTH,
        triggerOffsetTop: nextOffsetTop,
        viewportSize,
      });
      nextOffsetTop += GRID_CONTEXT_MENU_ITEM_HEIGHT;
      return;
    }

    nextOffsetTop += GRID_CONTEXT_MENU_ITEM_HEIGHT;
  });

  return { offsetTop: nextOffsetTop };
}

function layoutGridContextMenuStructuralSection({
  offsetTop,
  rootRect,
  section,
  submenus,
  viewportSize,
}: {
  offsetTop: number;
  rootRect: GridContextMenuRootRect;
  section: GridContextMenuSectionSource;
  submenus: GridContextMenuSubmenuViewModels;
  viewportSize: GridContextMenuViewportSize;
}): { offsetTop: number } {
  let nextOffsetTop = offsetTop;

  section.items.forEach((item) => {
    if (item.kind === "tableStructural") {
      if (!submenus.tableStructural) {
        submenus.tableStructural = createGridContextMenuSubmenuRect({
          rootRect,
          submenuHeight: getGridContextMenuTableSubmenuHeight(item),
          submenuWidth: GRID_CONTEXT_MENU_TABLE_SUBMENU_WIDTH,
          triggerOffsetTop: nextOffsetTop,
          viewportSize,
        });
      }
      nextOffsetTop += GRID_CONTEXT_MENU_ITEM_HEIGHT
        + GRID_CONTEXT_MENU_SEPARATOR_HEIGHT;
      return;
    }

    nextOffsetTop += GRID_CONTEXT_MENU_ITEM_HEIGHT;
  });

  return { offsetTop: nextOffsetTop };
}

function createGridContextMenuSubmenuRect({
  rootRect,
  submenuHeight,
  submenuWidth,
  triggerOffsetTop,
  viewportSize,
}: {
  rootRect: GridContextMenuRootRect;
  submenuHeight: number;
  submenuWidth: number;
  triggerOffsetTop: number;
  viewportSize: GridContextMenuViewportSize;
}): GridContextMenuSubmenuRect {
  const triggerTop = rootRect.top + triggerOffsetTop;
  const triggerWidth = rootRect.width - GRID_CONTEXT_MENU_ROOT_PADDING * 2;
  const triggerRight = rootRect.left + rootRect.width
    - GRID_CONTEXT_MENU_ROOT_PADDING;
  const openRight = triggerRight + submenuWidth
    <= viewportSize.width - GRID_CONTEXT_MENU_VIEWPORT_PADDING;
  const viewportTop = Math.min(
    viewportSize.height - submenuHeight - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
    Math.max(
      GRID_CONTEXT_MENU_VIEWPORT_PADDING,
      triggerTop - GRID_CONTEXT_MENU_SUBMENU_VERTICAL_OFFSET,
    ),
  );

  return {
    left: openRight
      ? triggerWidth - GRID_CONTEXT_MENU_SUBMENU_HORIZONTAL_OVERLAP
      : -submenuWidth + GRID_CONTEXT_MENU_SUBMENU_HORIZONTAL_OVERLAP,
    top: viewportTop - triggerTop,
    width: submenuWidth,
  };
}

function getGridContextMenuPasteSpecialSubmenuHeight(
  item: GridContextMenuItemSource,
) {
  return GRID_CONTEXT_MENU_ROOT_PADDING * 2
    + getReadonlyArray(item.items).length * GRID_CONTEXT_MENU_ITEM_HEIGHT;
}

function getGridContextMenuTableSubmenuHeight(
  item: GridContextMenuItemSource,
) {
  const rowItemCount = getReadonlyArray(item.rowItems).length;
  const columnItemCount = getReadonlyArray(item.columnItems).length;
  const separatorHeight = rowItemCount > 0 && columnItemCount > 0
    ? GRID_CONTEXT_MENU_SEPARATOR_HEIGHT
    : 0;

  return GRID_CONTEXT_MENU_ROOT_PADDING * 2
    + (rowItemCount + columnItemCount) * GRID_CONTEXT_MENU_ITEM_HEIGHT
    + separatorHeight;
}

interface GridContextMenuSectionSource {
  kind: string;
  items: readonly GridContextMenuItemSource[];
}

interface GridContextMenuItemSource {
  kind: string;
  columnItems?: readonly unknown[];
  items?: readonly unknown[];
  rowItems?: readonly unknown[];
}

function getGridContextMenuSections(
  model: unknown,
): readonly GridContextMenuSectionSource[] {
  if (!isObjectRecord(model)) return [];
  const sections = model.sections;
  if (!Array.isArray(sections)) return [];

  return sections.filter(isGridContextMenuSectionSource);
}

function isGridContextMenuSectionSource(
  value: unknown,
): value is GridContextMenuSectionSource {
  return isObjectRecord(value)
    && typeof value.kind === "string"
    && Array.isArray(value.items)
    && value.items.every(isGridContextMenuItemSource);
}

function isGridContextMenuItemSource(
  value: unknown,
): value is GridContextMenuItemSource {
  return isObjectRecord(value) && typeof value.kind === "string";
}

function isObjectRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function getReadonlyArray(value: unknown): readonly unknown[] {
  return Array.isArray(value) ? value : [];
}
