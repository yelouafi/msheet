import { useEffect, useRef, useState, type KeyboardEvent, type MouseEvent } from "react";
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
import { publishUiFeedback } from "../ui-feedback";

interface SheetMenuState {
  left: number;
  sheetId: string;
  top: number;
}

export function SheetTabs() {
  const { actions, viewModel } = useSheetTabsModel();
  const { activeSheetId, sheetTabs } = viewModel;
  const { dispatchCommand } = actions;
  const { t } = useUiStrings();
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editName, setEditName] = useState("");
  const [allSheetsOpen, setAllSheetsOpen] = useState(false);
  const [sheetMenu, setSheetMenu] = useState<SheetMenuState | null>(null);
  const [deleteSheetId, setDeleteSheetId] = useState<string | null>(null);
  const [canScrollLeft, setCanScrollLeft] = useState(false);
  const [canScrollRight, setCanScrollRight] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const tabListRef = useRef<HTMLDivElement>(null);
  const tabRefs = useRef(new Map<string, HTMLButtonElement>());
  const activeDeleteSheet = sheetTabs.find((sheet) => sheet.id === deleteSheetId) ?? null;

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
    if (!allSheetsOpen && !sheetMenu) return undefined;
    const dismiss = () => {
      setAllSheetsOpen(false);
      setSheetMenu(null);
    };
    const handleKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === "Escape") dismiss();
    };
    document.addEventListener("pointerdown", dismiss);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerdown", dismiss);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [allSheetsOpen, sheetMenu]);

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
      top: Math.max(8, Math.min(top - 92, window.innerHeight - 104)),
    });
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
          {sheetTabs.map(({ id, name }, index) => (
            <div key={id} className="shrink-0">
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
                  className={`h-[29px] max-w-[180px] truncate rounded-t border border-b-0 px-3 text-[12px] outline-none focus-visible:ring-2 focus-visible:ring-green-600/30 ${
                    id === activeSheetId
                      ? "border-gray-300 bg-white font-medium text-gray-900"
                      : "border-transparent bg-gray-50 text-gray-600 hover:bg-gray-200"
                  }`}
                  onClick={() => dispatchCommand({ kind: "setActiveSheet", sheetId: id })}
                  onContextMenu={(event) => handleContextMenu(event, id)}
                  onDoubleClick={() => beginRename(id, name)}
                  onKeyDown={(event) => handleTabKeyDown(event, index, id, name)}
                  title={`${name} · ${t("sheet.keyboardHint")}`}
                >
                  {name}
                </button>
              )}
            </div>
          ))}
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
              const sheet = sheetTabs.find((candidate) => candidate.id === sheetMenu.sheetId);
              if (sheet) beginRename(sheet.id, sheet.name);
            }}
          >
            <span>{t("sheet.rename")}</span>
            <MenuShortcut>F2</MenuShortcut>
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
        <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
          <div
            role="dialog"
            aria-modal="true"
            aria-label={t("sheet.deleteTitle")}
            className="w-full max-w-[380px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
          >
            <h2 className="text-[18px] font-semibold text-gray-900">{t("sheet.deleteTitle")}</h2>
            <p className="mt-2 text-[13px] leading-5 text-gray-600">
              {t("sheet.deleteDescription", { name: activeDeleteSheet.name })}
            </p>
            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
                onClick={() => setDeleteSheetId(null)}
              >
                {t("sheet.cancel")}
              </button>
              <button
                type="button"
                className="rounded-lg bg-red-600 px-4 py-2 text-[13px] font-medium text-white hover:bg-red-700"
                onClick={() => {
                  if (dispatchCommand({ kind: "removeSheet", sheetId: activeDeleteSheet.id })) {
                    publishUiFeedback({ code: "sheetDeleted", detail: activeDeleteSheet.name });
                  }
                  setDeleteSheetId(null);
                }}
              >
                {t("sheet.delete")}
              </button>
            </div>
          </div>
        </div>,
        document.body,
      ) : null}
    </>
  );
}
