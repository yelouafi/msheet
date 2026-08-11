import {
  useEffect,
  useRef,
  useState,
  type KeyboardEvent,
  type MouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { createPortal } from "react-dom";
import { useUiStrings } from "./ui-i18n";
import { useSheetTabsModel } from "./use-sheet-tabs-model";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
  MenuShortcut,
  MenuSeparator,
} from "./menu-primitives";
import {
  focusMenuElement,
  getFocusableMenuElements,
} from "./menu-keyboard";
import { publishUiFeedback } from "../ui-feedback";
import type {
  SpreadsheetMoveCopySheetReadModel,
  SpreadsheetSheetTabColorReadModel,
} from "./spreadsheet-ui-session";
import { MoveCopySheetDialog } from "./MoveCopySheetDialog";
import { UnhideSheetDialog } from "./UnhideSheetDialog";
import { DeleteSheetDialog } from "./DeleteSheetDialog";
import { SheetTabColorDialog } from "./SheetTabColorDialog";

interface SheetMenuState {
  left: number;
  sheetId: string;
  top: number;
}

interface SheetTabDragIntent {
  destinationIndex: number;
  dragging: boolean;
  pointerId: number;
  sourceSheetId: string;
  startX: number;
  startY: number;
}

interface SheetTabDragPreview {
  destinationIndex: number;
  sourceSheetId: string;
}

const SHEET_TAB_DRAG_THRESHOLD = 6;

function resolveSheetTabDropIndex(
  sheetIds: readonly string[],
  tabElements: ReadonlyMap<string, HTMLButtonElement>,
  sourceSheetId: string,
  clientX: number,
): number {
  const remainingSheetIds = sheetIds.filter((id) => id !== sourceSheetId);
  for (let index = 0; index < remainingSheetIds.length; index += 1) {
    const rect = tabElements.get(remainingSheetIds[index]!)?.getBoundingClientRect();
    if (rect && clientX < rect.left + rect.width / 2) return index;
  }
  return remainingSheetIds.length;
}

export function SheetTabs() {
  const { actions, viewModel, visibilityModel } = useSheetTabsModel();
  const { activeSheetId, sheetTabs } = viewModel;
  const { canHideSheet, hiddenSheets } = visibilityModel;
  const { dispatchCommand, getMoveCopyModel, getTabColorModel } = actions;
  const { t } = useUiStrings();
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editName, setEditName] = useState("");
  const [allSheetsOpen, setAllSheetsOpen] = useState(false);
  const [sheetMenu, setSheetMenu] = useState<SheetMenuState | null>(null);
  const [deleteSheetId, setDeleteSheetId] = useState<string | null>(null);
  const [moveCopyModel, setMoveCopyModel] =
    useState<SpreadsheetMoveCopySheetReadModel | null>(null);
  const [tabColorModel, setTabColorModel] =
    useState<SpreadsheetSheetTabColorReadModel | null>(null);
  const [unhideOpen, setUnhideOpen] = useState(false);
  const [canScrollLeft, setCanScrollLeft] = useState(false);
  const [canScrollRight, setCanScrollRight] = useState(false);
  const [dragPreview, setDragPreview] = useState<SheetTabDragPreview | null>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const sheetMenuRef = useRef<HTMLDivElement>(null);
  const tabListRef = useRef<HTMLDivElement>(null);
  const tabRefs = useRef(new Map<string, HTMLButtonElement>());
  const sheetTabsRef = useRef(sheetTabs);
  const dispatchCommandRef = useRef(dispatchCommand);
  const dragIntentRef = useRef<SheetTabDragIntent | null>(null);
  const suppressClickSheetIdRef = useRef<string | null>(null);
  const previousBodyInteractionRef = useRef<{
    cursor: string;
    userSelect: string;
  } | null>(null);
  const activeDeleteSheet = sheetTabs.find((sheet) => sheet.id === deleteSheetId) ?? null;
  const sheetMenuIndex = sheetMenu
    ? sheetTabs.findIndex((sheet) => sheet.id === sheetMenu.sheetId)
    : -1;
  const draggedRemainingSheetIds = dragPreview
    ? sheetTabs
      .filter((sheet) => sheet.id !== dragPreview.sourceSheetId)
      .map((sheet) => sheet.id)
    : [];
  const dragInsertionBeforeId = dragPreview
    ? draggedRemainingSheetIds[dragPreview.destinationIndex] ?? null
    : null;
  const dragInsertionAfterId = dragPreview
    && dragPreview.destinationIndex === draggedRemainingSheetIds.length
    ? draggedRemainingSheetIds[draggedRemainingSheetIds.length - 1] ?? null
    : null;

  sheetTabsRef.current = sheetTabs;
  dispatchCommandRef.current = dispatchCommand;

  useEffect(() => {
    const tabList = tabListRef.current;
    if (!tabList) return undefined;
    const update = () => {
      setCanScrollLeft(tabList.scrollLeft > 1);
      setCanScrollRight(tabList.scrollLeft + tabList.clientWidth < tabList.scrollWidth - 1);
    };
    update();
    tabList.addEventListener("scroll", update, { passive: true });
    window.addEventListener("resize", update);
    const frame = requestAnimationFrame(update);
    return () => {
      cancelAnimationFrame(frame);
      tabList.removeEventListener("scroll", update);
      window.removeEventListener("resize", update);
    };
  }, [sheetTabs.length]);

  useEffect(() => {
    const activeTab = tabRefs.current.get(activeSheetId);
    activeTab?.scrollIntoView?.({ behavior: "smooth", block: "nearest", inline: "nearest" });
  }, [activeSheetId]);

  useEffect(() => {
    if (!sheetMenu) return undefined;
    const frame = requestAnimationFrame(() => {
      const menu = sheetMenuRef.current;
      if (menu) focusMenuElement(getFocusableMenuElements(menu)[0]);
    });
    return () => cancelAnimationFrame(frame);
  }, [sheetMenu]);

  useEffect(() => {
    if (!allSheetsOpen && !sheetMenu) return undefined;
    const dismiss = () => {
      setAllSheetsOpen(false);
      setSheetMenu(null);
    };
    const handleKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Escape") return;
      const sheetId = sheetMenu?.sheetId;
      dismiss();
      if (sheetId) {
        requestAnimationFrame(() => {
          const target = tabRefs.current.get(sheetId)
            ?? document.querySelector<HTMLButtonElement>(
              '[data-testid="sheet-tab"][aria-selected="true"]',
            );
          target?.focus();
        });
      }
    };
    document.addEventListener("pointerdown", dismiss);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerdown", dismiss);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [allSheetsOpen, sheetMenu]);

  useEffect(() => {
    const restoreBodyInteraction = () => {
      const previous = previousBodyInteractionRef.current;
      if (!previous) return;
      document.body.style.cursor = previous.cursor;
      document.body.style.userSelect = previous.userSelect;
      previousBodyInteractionRef.current = null;
    };
    const clearDrag = () => {
      dragIntentRef.current = null;
      setDragPreview(null);
      restoreBodyInteraction();
    };
    const resolveDestinationIndex = (sourceSheetId: string, clientX: number) => (
      resolveSheetTabDropIndex(
        sheetTabsRef.current.map((sheet) => sheet.id),
        tabRefs.current,
        sourceSheetId,
        clientX,
      )
    );
    const handlePointerMove = (event: PointerEvent) => {
      const current = dragIntentRef.current;
      if (!current || current.pointerId !== event.pointerId) return;

      if (!current.dragging) {
        const distance = Math.hypot(
          event.clientX - current.startX,
          event.clientY - current.startY,
        );
        if (distance < SHEET_TAB_DRAG_THRESHOLD) return;
        previousBodyInteractionRef.current = {
          cursor: document.body.style.cursor,
          userSelect: document.body.style.userSelect,
        };
        document.body.style.cursor = "grabbing";
        document.body.style.userSelect = "none";
        current.dragging = true;
      }

      event.preventDefault();
      current.destinationIndex = resolveDestinationIndex(
        current.sourceSheetId,
        event.clientX,
      );
      setDragPreview({
        destinationIndex: current.destinationIndex,
        sourceSheetId: current.sourceSheetId,
      });
    };
    const handlePointerUp = (event: PointerEvent) => {
      const current = dragIntentRef.current;
      if (!current || current.pointerId !== event.pointerId) return;
      if (!current.dragging) {
        clearDrag();
        return;
      }

      event.preventDefault();
      const destinationIndex = resolveDestinationIndex(
        current.sourceSheetId,
        event.clientX,
      );
      const currentTabs = sheetTabsRef.current;
      const sourceIndex = currentTabs.findIndex(
        (sheet) => sheet.id === current.sourceSheetId,
      );
      const sourceSheet = currentTabs[sourceIndex];
      suppressClickSheetIdRef.current = current.sourceSheetId;
      window.setTimeout(() => {
        if (suppressClickSheetIdRef.current === current.sourceSheetId) {
          suppressClickSheetIdRef.current = null;
        }
      }, 0);
      clearDrag();

      if (
        sourceIndex >= 0
        && destinationIndex !== sourceIndex
        && dispatchCommandRef.current({
          kind: "moveSheet",
          sheetId: current.sourceSheetId,
          targetIndex: destinationIndex,
        })
      ) {
        publishUiFeedback({ code: "sheetMoved", detail: sourceSheet?.name });
      }
    };
    const handlePointerCancel = (event: PointerEvent) => {
      const current = dragIntentRef.current;
      if (!current || current.pointerId !== event.pointerId) return;
      clearDrag();
    };
    const handleKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Escape" || !dragIntentRef.current) return;
      event.preventDefault();
      clearDrag();
    };
    const handleBlur = () => {
      if (dragIntentRef.current) clearDrag();
    };

    window.addEventListener("pointermove", handlePointerMove, true);
    window.addEventListener("pointerup", handlePointerUp, true);
    window.addEventListener("pointercancel", handlePointerCancel, true);
    window.addEventListener("keydown", handleKeyDown, true);
    window.addEventListener("blur", handleBlur);
    return () => {
      window.removeEventListener("pointermove", handlePointerMove, true);
      window.removeEventListener("pointerup", handlePointerUp, true);
      window.removeEventListener("pointercancel", handlePointerCancel, true);
      window.removeEventListener("keydown", handleKeyDown, true);
      window.removeEventListener("blur", handleBlur);
      dragIntentRef.current = null;
      restoreBodyInteraction();
    };
  }, []);

  const beginRename = (sheetId: string, name: string) => {
    setEditingId(sheetId);
    setEditName(name);
    setSheetMenu(null);
    requestAnimationFrame(() => {
      inputRef.current?.focus();
      inputRef.current?.select();
    });
  };
  const finishRename = () => {
    if (editingId && editName.trim()) {
      if (dispatchCommand({ kind: "renameSheet", sheetId: editingId, name: editName.trim() })) {
        publishUiFeedback({ code: "sheetRenamed", detail: editName.trim() });
      }
    }
    setEditingId(null);
  };
  const openSheetMenu = (sheetId: string, left: number, top: number) => {
    setAllSheetsOpen(false);
    setSheetMenu({
      left: Math.max(8, Math.min(left, window.innerWidth - 188)),
      sheetId,
      top: Math.max(8, Math.min(top - 332, window.innerHeight - 344)),
    });
  };
  const restoreSheetTabFocus = (preferredSheetId?: string) => {
    window.setTimeout(() => {
      const target = preferredSheetId
        ? tabRefs.current.get(preferredSheetId)
        : undefined;
      (target ?? document.querySelector<HTMLButtonElement>(
        '[data-testid="sheet-tab"][aria-selected="true"]',
      ))?.focus();
    }, 0);
  };
  const moveSheet = (sheetId: string, targetIndex: number) => {
    const sheet = sheetTabs.find((candidate) => candidate.id === sheetId);
    if (dispatchCommand({ kind: "moveSheet", sheetId, targetIndex })) {
      publishUiFeedback({ code: "sheetMoved", detail: sheet?.name });
    }
    setSheetMenu(null);
    restoreSheetTabFocus(sheetId);
  };
  const startSheetTabDrag = (
    event: ReactPointerEvent<HTMLButtonElement>,
    sourceSheetId: string,
  ) => {
    if (
      event.button !== 0
      || !event.isPrimary
      || sheetTabs.length <= 1
      || dragIntentRef.current
    ) {
      return;
    }
    dragIntentRef.current = {
      destinationIndex: sheetTabs.findIndex((sheet) => sheet.id === sourceSheetId),
      dragging: false,
      pointerId: event.pointerId,
      sourceSheetId,
      startX: event.clientX,
      startY: event.clientY,
    };
  };
  const handleTabKeyDown = (
    event: KeyboardEvent<HTMLButtonElement>,
    index: number,
    sheetId: string,
    name: string,
  ) => {
    if (event.key === "F2") {
      event.preventDefault();
      beginRename(sheetId, name);
      return;
    }
    if (event.key === "ContextMenu" || (event.shiftKey && event.key === "F10")) {
      event.preventDefault();
      const rect = event.currentTarget.getBoundingClientRect();
      openSheetMenu(sheetId, rect.left, rect.top);
      return;
    }
    if (event.key !== "ArrowLeft" && event.key !== "ArrowRight") return;
    event.preventDefault();
    const delta = event.key === "ArrowRight" ? 1 : -1;
    const next = sheetTabs[(index + delta + sheetTabs.length) % sheetTabs.length];
    if (!next) return;
    dispatchCommand({ kind: "setActiveSheet", sheetId: next.id });
    requestAnimationFrame(() => tabRefs.current.get(next.id)?.focus());
  };
  const handleContextMenu = (
    event: MouseEvent<HTMLButtonElement>,
    sheetId: string,
  ) => {
    event.preventDefault();
    openSheetMenu(sheetId, event.clientX, event.clientY);
  };

  return (
    <>
      <div className="flex h-[32px] shrink-0 items-end border-t border-gray-300 bg-gray-100 px-1">
        <div className="relative shrink-0 pb-0.5">
          <button
            type="button"
            className="flex h-7 w-8 items-center justify-center rounded text-[15px] text-gray-500 hover:bg-gray-200 hover:text-gray-800"
            aria-label={t("sheet.allSheets")}
            aria-haspopup="menu"
            aria-expanded={allSheetsOpen}
            onClick={(event) => {
              event.stopPropagation();
              setSheetMenu(null);
              setAllSheetsOpen((open) => !open);
            }}
          >
            <span aria-hidden>≡</span>
          </button>
          {allSheetsOpen ? (
            <div
              role="menu"
              aria-label={t("sheet.allSheets")}
              className={`absolute bottom-full left-0 z-[100] mb-1 max-h-[260px] min-w-[210px] overflow-y-auto ${MENU_SURFACE_CLASS}`}
              onPointerDown={(event) => event.stopPropagation()}
              onKeyDown={handleMenuKeyboardNavigation}
            >
              {sheetTabs.map((sheet) => (
                <button
                  key={sheet.id}
                  type="button"
                  role="menuitemradio"
                  aria-checked={sheet.id === activeSheetId}
                  className={getMenuItemClass()}
                  onClick={() => {
                    dispatchCommand({ kind: "setActiveSheet", sheetId: sheet.id });
                    setAllSheetsOpen(false);
                  }}
                >
                  <span className="w-3 text-green-700" aria-hidden>{sheet.id === activeSheetId ? "✓" : ""}</span>
                  <span
                    aria-hidden
                    data-testid="all-sheets-tab-color-marker"
                    data-color={sheet.color ?? ""}
                    className={`h-2.5 w-2.5 shrink-0 rounded-full ${
                      sheet.color === "#ffffff"
                        ? "border border-gray-500 shadow-sm"
                        : sheet.color
                          ? "border border-black/20"
                          : "border border-transparent"
                    }`}
                    style={{ backgroundColor: sheet.color ?? "transparent" }}
                  />
                  <span className="max-w-[220px] truncate">{sheet.name}</span>
                </button>
              ))}
            </div>
          ) : null}
        </div>
        <button
          type="button"
          className="mb-0.5 flex h-7 w-6 shrink-0 items-center justify-center rounded text-gray-500 hover:bg-gray-200 disabled:text-gray-300 disabled:hover:bg-transparent"
          aria-label={t("sheet.scrollLeft")}
          title={t("sheet.scrollLeft")}
          disabled={!canScrollLeft}
          onClick={() => tabListRef.current?.scrollBy({ behavior: "smooth", left: -220 })}
        >
          ‹
        </button>
        <div
          ref={tabListRef}
          className="flex min-w-0 flex-1 items-end gap-1 overflow-x-auto px-0.5"
          role="tablist"
          aria-label={t("sheet.tabs")}
          aria-describedby="sheet-tabs-keyboard-hint"
        >
          {sheetTabs.map(({ color, id, name }, index) => {
            return (
              <div key={id} className="relative shrink-0">
                {dragInsertionBeforeId === id ? (
                  <span
                    aria-hidden
                    data-testid="sheet-tab-drop-indicator"
                    className="pointer-events-none absolute -left-[3px] bottom-0 z-10 h-[29px] w-0.5 rounded bg-green-700"
                  />
                ) : null}
                {editingId === id ? (
                  <input
                    ref={inputRef}
                    className="mb-0.5 h-[27px] w-[112px] rounded-t border border-green-600 bg-white px-2 text-[12px] outline-none ring-2 ring-green-600/20"
                    value={editName}
                    aria-label={t("sheet.rename")}
                    onChange={(event) => setEditName(event.target.value)}
                    onBlur={finishRename}
                    onKeyDown={(event) => {
                      if (event.key === "Enter") finishRename();
                      if (event.key === "Escape") setEditingId(null);
                    }}
                  />
                ) : (
                  <button
                    ref={(node) => {
                      if (node) tabRefs.current.set(id, node);
                      else tabRefs.current.delete(id);
                    }}
                    type="button"
                    role="tab"
                    aria-selected={id === activeSheetId}
                    tabIndex={id === activeSheetId ? 0 : -1}
                    data-sheet-id={id}
                    data-testid="sheet-tab"
                    data-dragging={dragPreview?.sourceSheetId === id ? "true" : undefined}
                    className={`relative h-[29px] max-w-[180px] touch-pan-y cursor-grab truncate rounded-t border border-b-0 px-3 text-[12px] outline-none focus-visible:ring-2 focus-visible:ring-green-600/30 active:cursor-grabbing ${
                      id === activeSheetId
                        ? "border-gray-300 bg-white font-medium text-gray-900"
                        : "border-transparent bg-gray-50 text-gray-600 hover:bg-gray-200"
                    } ${dragPreview?.sourceSheetId === id ? "opacity-55" : ""}`}
                    onClick={(event) => {
                      if (suppressClickSheetIdRef.current === id) {
                        event.preventDefault();
                        event.stopPropagation();
                        suppressClickSheetIdRef.current = null;
                        return;
                      }
                      dispatchCommand({ kind: "setActiveSheet", sheetId: id });
                    }}
                    onContextMenu={(event) => handleContextMenu(event, id)}
                    onDoubleClick={() => beginRename(id, name)}
                    onKeyDown={(event) => handleTabKeyDown(event, index, id, name)}
                    onPointerDown={(event) => startSheetTabDrag(event, id)}
                    title={`${name} · ${t("sheet.keyboardHint")}`}
                  >
                    {name}
                    {color ? (
                      <span
                        aria-hidden
                        data-testid="sheet-tab-color-indicator"
                        data-color={color}
                        className="pointer-events-none absolute inset-x-0 bottom-0 h-[3px]"
                        style={{
                          backgroundColor: color,
                          boxShadow: color === "#ffffff"
                            ? "inset 0 0 0 1px #6b7280"
                            : undefined,
                        }}
                      />
                    ) : null}
                  </button>
                )}
                {dragInsertionAfterId === id ? (
                  <span
                    aria-hidden
                    data-testid="sheet-tab-drop-indicator"
                    className="pointer-events-none absolute -right-[3px] bottom-0 z-10 h-[29px] w-0.5 rounded bg-green-700"
                  />
                ) : null}
              </div>
            );
          })}
        </div>
        <span id="sheet-tabs-keyboard-hint" className="sr-only">
          {t("sheet.keyboardHint")}
        </span>
        <button
          type="button"
          className="mb-0.5 flex h-7 w-6 shrink-0 items-center justify-center rounded text-gray-500 hover:bg-gray-200 disabled:text-gray-300 disabled:hover:bg-transparent"
          aria-label={t("sheet.scrollRight")}
          title={t("sheet.scrollRight")}
          disabled={!canScrollRight}
          onClick={() => tabListRef.current?.scrollBy({ behavior: "smooth", left: 220 })}
        >
          ›
        </button>
        <button
          type="button"
          data-testid="add-sheet-button"
          className="mb-0.5 ml-1 flex h-7 w-8 shrink-0 items-center justify-center rounded text-[16px] text-gray-500 hover:bg-gray-200 hover:text-gray-800"
          onClick={() => {
            if (dispatchCommand({ kind: "addSheet" })) publishUiFeedback({ code: "sheetAdded" });
          }}
          title={t("sheet.add")}
          aria-label={t("sheet.add")}
        >
          +
        </button>
      </div>

      {sheetMenu ? createPortal(
        <div
          ref={sheetMenuRef}
          role="menu"
          aria-label={t("sheet.actions")}
          data-testid="sheet-tab-menu"
          className={`fixed z-[110] w-[210px] ${MENU_SURFACE_CLASS}`}
          style={{ left: sheetMenu.left, top: sheetMenu.top }}
          onPointerDown={(event) => event.stopPropagation()}
          onKeyDown={handleMenuKeyboardNavigation}
        >
          <button
            type="button"
            role="menuitem"
            className={getMenuItemClass()}
            onClick={() => {
              setMoveCopyModel(getMoveCopyModel(sheetMenu.sheetId));
              setSheetMenu(null);
            }}
          >
            {t("sheet.moveOrCopy")}
          </button>
          <button
            type="button"
            role="menuitem"
            data-testid="duplicate-sheet-menu-item"
            className={getMenuItemClass()}
            onClick={() => {
              const sheet = sheetTabs.find(
                (candidate) => candidate.id === sheetMenu.sheetId,
              );
              if (dispatchCommand({
                kind: "duplicateSheet",
                sheetId: sheetMenu.sheetId,
              })) {
                publishUiFeedback({ code: "sheetCopied", detail: sheet?.name });
              }
              setSheetMenu(null);
              restoreSheetTabFocus();
            }}
          >
            {t("sheet.duplicate")}
          </button>
          <MenuSeparator />
          <button
            type="button"
            role="menuitem"
            disabled={sheetMenuIndex <= 0}
            className={getMenuItemClass({ disabled: sheetMenuIndex <= 0 })}
            onClick={() => moveSheet(sheetMenu.sheetId, sheetMenuIndex - 1)}
          >
            {t("sheet.moveLeft")}
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={sheetMenuIndex < 0 || sheetMenuIndex >= sheetTabs.length - 1}
            className={getMenuItemClass({
              disabled: sheetMenuIndex < 0 || sheetMenuIndex >= sheetTabs.length - 1,
            })}
            onClick={() => moveSheet(sheetMenu.sheetId, sheetMenuIndex + 1)}
          >
            {t("sheet.moveRight")}
          </button>
          <MenuSeparator />
          <button
            type="button"
            role="menuitem"
            className={getMenuItemClass()}
            onClick={() => {
              const sheet = sheetTabs.find((candidate) => candidate.id === sheetMenu.sheetId);
              if (sheet) beginRename(sheet.id, sheet.name);
            }}
          >
            <span>{t("sheet.rename")}</span>
            <MenuShortcut>F2</MenuShortcut>
          </button>
          <button
            type="button"
            role="menuitem"
            data-testid="sheet-tab-color-menu-item"
            className={getMenuItemClass()}
            onClick={() => {
              setTabColorModel(getTabColorModel(sheetMenu.sheetId));
              setSheetMenu(null);
            }}
          >
            {t("sheet.tabColor")}
          </button>
          <MenuSeparator />
          <button
            type="button"
            role="menuitem"
            data-testid="hide-sheet-menu-item"
            disabled={!canHideSheet}
            className={getMenuItemClass({ disabled: !canHideSheet })}
            onClick={() => {
              const sheet = sheetTabs.find(
                (candidate) => candidate.id === sheetMenu.sheetId,
              );
              if (dispatchCommand({ kind: "hideSheet", sheetId: sheetMenu.sheetId })) {
                publishUiFeedback({ code: "sheetHidden", detail: sheet?.name });
              }
              setSheetMenu(null);
              restoreSheetTabFocus();
            }}
          >
            {t("sheet.hide")}
          </button>
          <button
            type="button"
            role="menuitem"
            data-testid="unhide-sheet-menu-item"
            disabled={hiddenSheets.length === 0}
            className={getMenuItemClass({ disabled: hiddenSheets.length === 0 })}
            onClick={() => {
              setUnhideOpen(true);
              setSheetMenu(null);
            }}
          >
            {t("sheet.unhideMenu")}
          </button>
          <MenuSeparator />
          <button
            type="button"
            role="menuitem"
            disabled={sheetTabs.length <= 1}
            className={getMenuItemClass({
              destructive: true,
              disabled: sheetTabs.length <= 1,
            })}
            onClick={() => {
              setDeleteSheetId(sheetMenu.sheetId);
              setSheetMenu(null);
            }}
          >
            {t("sheet.delete")}
          </button>
        </div>,
        document.body,
      ) : null}

      {activeDeleteSheet ? createPortal(
        <DeleteSheetDialog
          name={activeDeleteSheet.name}
          onClose={() => setDeleteSheetId(null)}
          onConfirm={() => {
            if (dispatchCommand({ kind: "removeSheet", sheetId: activeDeleteSheet.id })) {
              publishUiFeedback({ code: "sheetDeleted", detail: activeDeleteSheet.name });
            }
          }}
        />,
        document.body,
      ) : null}

      {moveCopyModel ? createPortal(
        <MoveCopySheetDialog
          model={moveCopyModel}
          onClose={() => setMoveCopyModel(null)}
          onSubmit={(copy, targetIndex) => {
            const handled = dispatchCommand({
              kind: "moveOrCopySheet",
              copy,
              sheetId: moveCopyModel.sheetId,
              targetIndex,
            });
            if (handled) {
              publishUiFeedback({
                code: copy ? "sheetCopied" : "sheetMoved",
                detail: moveCopyModel.sheetName,
              });
            }
            return handled;
          }}
        />,
        document.body,
      ) : null}

      {tabColorModel ? createPortal(
        <SheetTabColorDialog
          model={tabColorModel}
          onClose={() => setTabColorModel(null)}
          onSubmit={(color) => {
            const handled = dispatchCommand({
              kind: "setSheetTabColor",
              color,
              sheetId: tabColorModel.sheetId,
            });
            if (handled) {
              publishUiFeedback({
                code: color ? "sheetTabColorSet" : "sheetTabColorCleared",
                detail: tabColorModel.sheetName,
              });
            }
            return handled;
          }}
        />,
        document.body,
      ) : null}

      {unhideOpen && hiddenSheets.length > 0 ? createPortal(
        <UnhideSheetDialog
          hiddenSheets={hiddenSheets}
          onClose={() => setUnhideOpen(false)}
          onSubmit={(sheetId) => {
            const sheet = hiddenSheets.find((candidate) => candidate.id === sheetId);
            const handled = dispatchCommand({ kind: "unhideSheet", sheetId });
            if (handled) {
              publishUiFeedback({ code: "sheetUnhidden", detail: sheet?.name });
            }
            return handled;
          }}
        />,
        document.body,
      ) : null}
    </>
  );
}
